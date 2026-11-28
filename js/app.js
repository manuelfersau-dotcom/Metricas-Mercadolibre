/* Dashboard behavior, data processing, and rendering. */
let trendChartInstance = null;
let scatterChartInstance = null;
let currentAnalysis = null;
let persistTimer = null;
let appNoticeTimer = null;

/* =========================================================================
   FORMATTERS & UTILITIES
   ========================================================================= */
function formatCLP(val) {
  if (val === null || val === undefined || Number.isNaN(val)) return '—';
  const rounded = Math.round(val);
  return '$' + rounded.toLocaleString('es-CL');
}

function formatInt(val) {
  if (val === null || val === undefined || Number.isNaN(val)) return '—';
  return Math.round(val).toLocaleString('es-CL');
}

function formatPct(val, decimals) {
  if (val === null || val === undefined || Number.isNaN(val)) return '—';
  const d = decimals !== undefined ? decimals : 2;
  return val.toFixed(d).replace('.', ',') + '%';
}

function formatRoas(val) {
  if (val === null || val === undefined || Number.isNaN(val) || !Number.isFinite(val)) return '—';
  return val.toFixed(2).replace('.', ',') + 'x';
}

function escapeHtml(str) {
  if (str === null || str === undefined) return '';
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function normalizeText(str) {
  if (!str) return '';
  return String(str)
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9\s%]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function parseSmartNumber(raw) {
  if (raw === null || raw === undefined) return NaN;
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : NaN;
  let s = String(raw).trim();
  if (!s || s === '-' || s === '—' || s === 'N/A' || s === 'n/a') return NaN;

  let negative = false;
  if (s.startsWith('(') && s.endsWith(')')) {
    negative = true;
    s = s.slice(1, -1);
  }
  if (s.startsWith('-')) {
    negative = true;
    s = s.slice(1);
  }

  s = s.replace(/CLP|USD|ARS|MXN|\$|%|pts|\s/gi, '');
  if (!s) return NaN;

  const hasDot = s.includes('.');
  const hasComma = s.includes(',');

  if (hasDot && hasComma) {
    if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
      // Latam/CL style: 1.234.567,89
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      // US style: 1,234,567.89
      s = s.replace(/,/g, '');
    }
  } else if (hasComma) {
    const parts = s.split(',');
    if (parts.length === 2 && parts[1].length !== 3) {
      s = s.replace(',', '.');
    } else if (parts.length > 2) {
      s = s.replace(/,/g, '');
    } else {
      // Single comma with 3 digits after -> likely thousands separator unless tiny decimal
      if (parts[0].length <= 2 && Number(parts[0]) < 100 && parts[1].length === 3) {
        s = s.replace(',', '');
      } else {
        s = s.replace(',', '.');
      }
    }
  } else if (hasDot) {
    const parts = s.split('.');
    if (parts.length > 2) {
      s = s.replace(/\./g, '');
    } else if (parts.length === 2 && parts[1].length === 3 && parts[0].length >= 1) {
      // Ambiguous 19.990 vs 1.234 -> in Chile prices/counts with .000 are thousands
      s = s.replace(/\./g, '');
    }
  }

  const num = Number(s);
  if (!Number.isFinite(num)) return NaN;
  return negative ? -num : num;
}

function parseExcelOrTextDate(raw) {
  if (raw === null || raw === undefined || raw === '') return null;
  if (typeof raw === 'number' && raw > 25000 && raw < 70000) {
    const utcDays = Math.floor(raw - 25569);
    const d = new Date(utcDays * 86400 * 1000);
    if (!Number.isNaN(d.getTime())) {
      return d.toISOString().slice(0, 10);
    }
  }
  const s = String(raw).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const dm = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
  if (dm) {
    const day = dm[1].padStart(2, '0');
    const mon = dm[2].padStart(2, '0');
    const yr = dm[3].length === 2 ? '20' + dm[3] : dm[3];
    return `${yr}-${mon}-${day}`;
  }
  return s;
}

function getCssToken(name) {
  return getComputedStyle(document.documentElement).getPropertyValue(name).trim();
}

/* =========================================================================
   NATIVE FILE PARSERS (CSV / TXT / XLSX / XLS HTML-XML-BIFF8)
   ========================================================================= */
async function parseUploadedFile(file) {
  const name = file.name || 'archivo';
  const ext = name.split('.').pop().toLowerCase();
  const buffer = await file.arrayBuffer();
  const bytes = new Uint8Array(buffer);

  // Detect ZIP signature (PK\x03\x04) -> XLSX
  if (bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b) {
    return await parseXlsxBuffer(bytes);
  }

  // Detect OLE2 Compound Document (D0 CF 11 E0 A1 B1 1A E1) -> Binary XLS
  if (
    bytes.length >= 8 &&
    bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0 &&
    bytes[4] === 0xa1 && bytes[5] === 0xb1 && bytes[6] === 0x1a && bytes[7] === 0xe1
  ) {
    return parseBiff8Xls(bytes);
  }

  // Decode text (handle UTF-16LE BOM, UTF-8, or Windows-1252 fallback)
  const text = decodeTextSmart(bytes);
  const trimmed = text.trimStart();

  // HTML table saved as .xls or SpreadsheetML 2003 XML
  if (ext === 'xls' || trimmed.startsWith('<')) {
    if (/<table[\s>]/i.test(trimmed)) {
      return parseHtmlTable(text);
    }
    if (/Workbook|ss:Workbook|urn:schemas-microsoft-com:office:spreadsheet/i.test(trimmed)) {
      return parseSpreadsheetXml(text);
    }
  }

  // Delimited CSV / TXT
  return parseDelimitedText(text);
}

function decodeTextSmart(bytes) {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder('utf-16le').decode(bytes.slice(2));
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder('utf-16be').decode(bytes.slice(2));
  }
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return new TextDecoder('utf-8').decode(bytes.slice(3));
  }
  const utf8 = new TextDecoder('utf-8', { fatal: false }).decode(bytes);
  if (utf8.includes('\uFFFD')) {
    try {
      return new TextDecoder('windows-1252').decode(bytes);
    } catch (e) {
      return utf8;
    }
  }
  return utf8;
}

function parseDelimitedText(text) {
  const sampleLines = text.split(/\r\n|\n|\r/).filter(l => l.trim().length > 0).slice(0, 15);
  const candidates = [';', ',', '\t', '|'];
  let bestDelim = ',';
  let bestScore = -1;

  for (const delim of candidates) {
    let counts = [];
    for (const line of sampleLines) {
      let inQ = false;
      let c = 1;
      for (let i = 0; i < line.length; i++) {
        const ch = line[i];
        if (ch === '"') inQ = !inQ;
        else if (ch === delim && !inQ) c++;
      }
      counts.push(c);
    }
    const multiCols = counts.filter(c => c > 1).length;
    const avgCols = counts.reduce((a, b) => a + b, 0) / Math.max(1, counts.length);
    const score = multiCols * 10 + avgCols;
    if (multiCols > 0 && score > bestScore) {
      bestScore = score;
      bestDelim = delim;
    }
  }

  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const next = text[i + 1];
    if (inQuotes) {
      if (ch === '"' && next === '"') {
        field += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        field += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === bestDelim) {
        row.push(field.trim());
        field = '';
      } else if (ch === '\r' && next === '\n') {
        row.push(field.trim());
        rows.push(row);
        row = [];
        field = '';
        i++;
      } else if (ch === '\n' || ch === '\r') {
        row.push(field.trim());
        rows.push(row);
        row = [];
        field = '';
      } else {
        field += ch;
      }
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field.trim());
    rows.push(row);
  }
  return rows.filter(r => r.some(cell => String(cell).trim() !== ''));
}

function parseHtmlTable(html) {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const tables = Array.from(doc.querySelectorAll('table'));
  if (!tables.length) throw new Error('No se encontraron tablas dentro del archivo HTML/XLS.');
  let bestTable = tables[0];
  let maxRows = 0;
  for (const tbl of tables) {
    const rc = tbl.querySelectorAll('tr').length;
    if (rc > maxRows) {
      maxRows = rc;
      bestTable = tbl;
    }
  }
  const grid = [];
  bestTable.querySelectorAll('tr').forEach(tr => {
    const row = [];
    tr.querySelectorAll('th, td').forEach(cell => {
      row.push(cell.textContent.replace(/\s+/g, ' ').trim());
    });
    if (row.some(v => v !== '')) grid.push(row);
  });
  return grid;
}

function parseSpreadsheetXml(xmlText) {
  const doc = new DOMParser().parseFromString(xmlText, 'text/xml');
  const rowNodes = Array.from(doc.getElementsByTagName('*')).filter(el => el.localName === 'Row');
  const grid = [];
  for (const rNode of rowNodes) {
    const row = [];
    let colIdx = 0;
    for (const child of Array.from(rNode.children)) {
      if (child.localName !== 'Cell') continue;
      const idxAttr = child.getAttribute('ss:Index') || child.getAttribute('Index');
      if (idxAttr) {
        const target = parseInt(idxAttr, 10) - 1;
        while (colIdx < target) {
          row.push('');
          colIdx++;
        }
      }
      const dataEl = Array.from(child.children).find(c => c.localName === 'Data');
      row.push(dataEl ? dataEl.textContent.trim() : child.textContent.trim());
      colIdx++;
    }
    if (row.some(v => v !== '')) grid.push(row);
  }
  return grid;
}

/* =========================================================================
   PURE-JS XLSX PARSER (ZIP Central Directory + DecompressionStream)
   ========================================================================= */
async function parseXlsxBuffer(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

  // Find End of Central Directory (0x06054b50)
  let eocdOffset = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset === -1) throw new Error('El archivo .xlsx no tiene una estructura ZIP válida.');

  const cdSize = view.getUint32(eocdOffset + 12, true);
  const cdOffset = view.getUint32(eocdOffset + 16, true);

  const entries = {};
  let ptr = cdOffset;
  const tdUtf8 = new TextDecoder('utf-8');

  while (ptr < cdOffset + cdSize && ptr + 46 <= bytes.length) {
    if (view.getUint32(ptr, true) !== 0x02014b50) break;
    const method = view.getUint16(ptr + 10, true);
    const compSize = view.getUint32(ptr + 20, true);
    const nameLen = view.getUint16(ptr + 28, true);
    const extraLen = view.getUint16(ptr + 30, true);
    const commentLen = view.getUint16(ptr + 32, true);
    const localOffset = view.getUint32(ptr + 42, true);
    const entryName = tdUtf8.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));

    entries[entryName] = { method, compSize, localOffset };
    ptr += 46 + nameLen + extraLen + commentLen;
  }

  async function readZipEntryText(entryName) {
    const entry = entries[entryName];
    if (!entry) return null;
    const lp = entry.localOffset;
    if (view.getUint32(lp, true) !== 0x04034b50) return null;
    const fnLen = view.getUint16(lp + 26, true);
    const exLen = view.getUint16(lp + 28, true);
    const dataStart = lp + 30 + fnLen + exLen;
    const compressed = bytes.subarray(dataStart, dataStart + entry.compSize);

    let rawBytes;
    if (entry.method === 0) {
      rawBytes = compressed;
    } else if (entry.method === 8) {
      if (typeof DecompressionStream === 'undefined') {
        throw new Error('Tu navegador no soporta DecompressionStream para leer .xlsx directamente. Exporta el archivo a .csv e intenta de nuevo.');
      }
      const ds = new DecompressionStream('deflate-raw');
      const writer = ds.writable.getWriter();
      writer.write(compressed);
      writer.close();
      const ab = await new Response(ds.readable).arrayBuffer();
      rawBytes = new Uint8Array(ab);
    } else {
      throw new Error(`Método de compresión ZIP (${entry.method}) no soportado.`);
    }
    return tdUtf8.decode(rawBytes);
  }

  // Shared Strings
  const sharedStrings = [];
  const sstXml = await readZipEntryText('xl/sharedStrings.xml');
  if (sstXml) {
    const sstDoc = new DOMParser().parseFromString(sstXml, 'text/xml');
    const siList = sstDoc.getElementsByTagName('si');
    for (let i = 0; i < siList.length; i++) {
      const tNodes = siList[i].getElementsByTagName('t');
      let txt = '';
      for (let j = 0; j < tNodes.length; j++) {
        txt += tNodes[j].textContent || '';
      }
      sharedStrings.push(txt);
    }
  }

  // Find all worksheet XMLs and pick the richest one (ignoring tiny metadata sheets)
  const sheetNames = Object.keys(entries)
    .filter(k => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k))
    .sort((a, b) => {
      const na = parseInt(a.match(/\d+/)[0], 10);
      const nb = parseInt(b.match(/\d+/)[0], 10);
      return na - nb;
    });

  if (!sheetNames.length) throw new Error('No se encontraron hojas de cálculo en el archivo .xlsx.');

  let bestGrid = [];
  for (const sName of sheetNames) {
    const sheetXml = await readZipEntryText(sName);
    if (!sheetXml) continue;
    const grid = parseXlsxSheetXml(sheetXml, sharedStrings);
    if (grid.length > bestGrid.length) {
      bestGrid = grid;
    }
    // If first sheet already has substantial tabular rows, use it unless another sheet has far more
    if (bestGrid.length >= 5 && sName === sheetNames[0]) {
      break;
    }
  }
  return bestGrid;
}

function colRefToIndex(ref) {
  const m = /^([A-Za-z]+)\d+$/.exec(ref || '');
  if (!m) return -1;
  const letters = m[1].toUpperCase();
  let idx = 0;
  for (let i = 0; i < letters.length; i++) {
    idx = idx * 26 + (letters.charCodeAt(i) - 64);
  }
  return idx - 1;
}

function parseXlsxSheetXml(xmlText, sharedStrings) {
  const doc = new DOMParser().parseFromString(xmlText, 'text/xml');
  const rowEls = doc.getElementsByTagName('row');
  const grid = [];

  for (let r = 0; r < rowEls.length; r++) {
    const rowEl = rowEls[r];
    const cellEls = rowEl.getElementsByTagName('c');
    const rowArr = [];
    let fallbackCol = 0;

    for (let c = 0; c < cellEls.length; c++) {
      const cell = cellEls[c];
      const ref = cell.getAttribute('r');
      let colIdx = colRefToIndex(ref);
      if (colIdx < 0) colIdx = fallbackCol;
      fallbackCol = colIdx + 1;

      while (rowArr.length < colIdx) rowArr.push('');

      const t = cell.getAttribute('t') || '';
      let val = '';

      if (t === 'inlineStr') {
        const tEls = cell.getElementsByTagName('t');
        for (let k = 0; k < tEls.length; k++) val += tEls[k].textContent || '';
      } else {
        const vEl = cell.getElementsByTagName('v')[0];
        const rawV = vEl ? vEl.textContent : '';
        if (t === 's') {
          const idx = parseInt(rawV, 10);
          val = sharedStrings[idx] !== undefined ? sharedStrings[idx] : '';
        } else if (t === 'b') {
          val = rawV === '1' ? 'Sí' : 'No';
        } else if (t === 'str' || t === 'e') {
          val = rawV;
        } else {
          // Numeric or date serial
          const num = Number(rawV);
          val = rawV !== '' && Number.isFinite(num) ? num : rawV;
        }
      }
      rowArr[colIdx] = typeof val === 'string' ? val.trim() : val;
    }
    if (rowArr.some(v => v !== '' && v !== null && v !== undefined)) {
      grid.push(rowArr);
    }
  }
  return grid;
}

/* =========================================================================
   PURE-JS BINARY BIFF8 .XLS PARSER (OLE2 FAT + Workbook Stream)
   ========================================================================= */
function parseBiff8Xls(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const sectorShift = view.getUint16(30, true);
  const sectorSize = 1 << sectorShift;
  const dirStartSector = view.getInt32(48, true);

  // Build FAT
  const fatSectors = [];
  for (let i = 0; i < 109; i++) {
    const s = view.getInt32(76 + i * 4, true);
    if (s >= 0) fatSectors.push(s);
  }
  const fat = [];
  for (const fs of fatSectors) {
    const off = (fs + 1) * sectorSize;
    for (let p = 0; p < sectorSize; p += 4) {
      if (off + p + 4 <= bytes.length) fat.push(view.getInt32(off + p, true));
    }
  }

  function readChain(startSec) {
    const chunks = [];
    let cur = startSec;
    let guard = 0;
    while (cur >= 0 && cur < fat.length && guard < 10000) {
      const off = (cur + 1) * sectorSize;
      if (off + sectorSize <= bytes.length) {
        chunks.push(bytes.subarray(off, off + sectorSize));
      }
      cur = fat[cur];
      guard++;
    }
    const total = chunks.reduce((a, b) => a + b.length, 0);
    const out = new Uint8Array(total);
    let pos = 0;
    for (const ch of chunks) {
      out.set(ch, pos);
      pos += ch.length;
    }
    return out;
  }

  const dirBytes = readChain(dirStartSector);
  const dirView = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);
  let wbStart = -1;
  let wbSize = 0;

  for (let off = 0; off + 128 <= dirBytes.length; off += 128) {
    const nameLen = dirView.getUint16(off + 64, true);
    let entryName = '';
    for (let j = 0; j < Math.max(0, nameLen - 2); j += 2) {
      entryName += String.fromCharCode(dirView.getUint16(off + j, true));
    }
    if (entryName === 'Workbook' || entryName === 'Book') {
      wbStart = dirView.getInt32(off + 116, true);
      wbSize = dirView.getUint32(off + 120, true);
      break;
    }
  }

  if (wbStart < 0) {
    throw new Error('No se encontró el flujo Workbook en el archivo .xls binario. Prueba guardarlo como .xlsx o .csv.');
  }

  const wb = readChain(wbStart).subarray(0, wbSize || undefined);
  const wbView = new DataView(wb.buffer, wb.byteOffset, wb.byteLength);

  const sst = [];
  const cells = [];
  let inFirstSheet = false;
  let bofCount = 0;
  let pos = 0;

  function decodeRk(rk) {
    let num;
    if (rk & 0x02) {
      num = rk >> 2;
    } else {
      const buf = new ArrayBuffer(8);
      const dv = new DataView(buf);
      dv.setUint32(0, 0, true);
      dv.setUint32(4, rk & 0xfffffffc, true);
      num = dv.getFloat64(0, true);
    }
    return (rk & 0x01) ? num / 100 : num;
  }

  while (pos + 4 <= wb.length) {
    const recType = wbView.getUint16(pos, true);
    const recLen = wbView.getUint16(pos + 2, true);
    const dataOff = pos + 4;
    if (dataOff + recLen > wb.length) break;

    if (recType === 0x0809) {
      bofCount++;
      const subType = recLen >= 4 ? wbView.getUint16(dataOff + 2, true) : 0;
      if (subType === 0x0010) {
        inFirstSheet = bofCount === 2;
      }
    } else if (recType === 0x000a && inFirstSheet) {
      break; // EOF of first worksheet
    } else if (recType === 0x00fc) {
      // SST + possible CONTINUE (0x003c)
      const totalStrings = wbView.getUint32(dataOff + 4, true);
      const segs = [{ off: dataOff + 8, end: dataOff + recLen }];
      let scan = dataOff + recLen;
      while (scan + 4 <= wb.length && wbView.getUint16(scan, true) === 0x003c) {
        const cLen = wbView.getUint16(scan + 2, true);
        segs.push({ off: scan + 4, end: scan + 4 + cLen });
        scan += 4 + cLen;
      }
      let segIdx = 0;
      let cur = segs[0].off;

      function readByte() {
        while (segIdx < segs.length && cur >= segs[segIdx].end) {
          segIdx++;
          if (segIdx < segs.length) cur = segs[segIdx].off;
        }
        if (segIdx >= segs.length) return 0;
        return wb[cur++];
      }
      function readU16() {
        const lo = readByte();
        const hi = readByte();
        return lo | (hi << 8);
      }
      function readU32() {
        const b0 = readByte();
        const b1 = readByte();
        const b2 = readByte();
        const b3 = readByte();
        return (b0 | (b1 << 8) | (b2 << 16) | (b3 << 24)) >>> 0;
      }

      for (let s = 0; s < totalStrings && segIdx < segs.length; s++) {
        const cch = readU16();
        const flags = readByte();
        const isUnicode = (flags & 0x01) !== 0;
        const hasAsian = (flags & 0x04) !== 0;
        const hasRich = (flags & 0x08) !== 0;
        const richRuns = hasRich ? readU16() : 0;
        const asianSize = hasAsian ? readU32() : 0;

        let str = '';
        let unicodeNow = isUnicode;
        for (let chIdx = 0; chIdx < cch; chIdx++) {
          if (cur >= segs[segIdx].end) {
            segIdx++;
            if (segIdx >= segs.length) break;
            cur = segs[segIdx].off;
            const contFlag = wb[cur++];
            unicodeNow = (contFlag & 0x01) !== 0;
          }
          if (unicodeNow) {
            const code = readU16();
            str += String.fromCharCode(code);
          } else {
            str += String.fromCharCode(readByte());
          }
        }
        for (let r = 0; r < richRuns * 4; r++) readByte();
        for (let a = 0; a < asianSize; a++) readByte();
        sst.push(str.trim());
      }
      pos = scan;
      continue;
    } else if (inFirstSheet) {
      if (recType === 0x00fd && recLen >= 10) {
        const r = wbView.getUint16(dataOff, true);
        const c = wbView.getUint16(dataOff + 2, true);
        const idx = wbView.getUint32(dataOff + 6, true);
        cells.push({ r, c, val: sst[idx] !== undefined ? sst[idx] : '' });
      } else if (recType === 0x0203 && recLen >= 14) {
        const r = wbView.getUint16(dataOff, true);
        const c = wbView.getUint16(dataOff + 2, true);
        const num = wbView.getFloat64(dataOff + 6, true);
        cells.push({ r, c, val: num });
      } else if (recType === 0x027e && recLen >= 10) {
        const r = wbView.getUint16(dataOff, true);
        const c = wbView.getUint16(dataOff + 2, true);
        const rk = wbView.getInt32(dataOff + 6, true);
        cells.push({ r, c, val: decodeRk(rk) });
      } else if (recType === 0x00bd && recLen >= 10) {
        const r = wbView.getUint16(dataOff, true);
        const firstCol = wbView.getUint16(dataOff + 2, true);
        const n = Math.floor((recLen - 6) / 6);
        for (let k = 0; k < n; k++) {
          const rk = wbView.getInt32(dataOff + 4 + k * 6 + 2, true);
          cells.push({ r, c: firstCol + k, val: decodeRk(rk) });
        }
      } else if (recType === 0x0204 && recLen >= 8) {
        const r = wbView.getUint16(dataOff, true);
        const c = wbView.getUint16(dataOff + 2, true);
        const len = wbView.getUint16(dataOff + 6, true);
        let txt = '';
        for (let k = 0; k < len && dataOff + 8 + k < dataOff + recLen; k++) {
          txt += String.fromCharCode(wb[dataOff + 8 + k]);
        }
        cells.push({ r, c, val: txt.trim() });
      }
    }
    pos = dataOff + recLen;
  }

  if (!cells.length) {
    throw new Error('No se pudieron extraer filas de la primera hoja .xls. Exporta el archivo desde Excel como .xlsx o .csv.');
  }

  const maxRow = cells.reduce((m, x) => Math.max(m, x.r), 0);
  const grid = Array.from({ length: maxRow + 1 }, () => []);
  for (const cell of cells) {
    while (grid[cell.r].length < cell.c) grid[cell.r].push('');
    grid[cell.r][cell.c] = cell.val;
  }
  return grid.filter(r => r.some(v => v !== '' && v !== undefined && v !== null));
}

/* =========================================================================
   SMART COLUMN DETECTION & MAPPING
   ========================================================================= */
const BUSINESS_FIELDS = [
  { key: 'date', label: 'Fecha / Período', patterns: ['fecha', 'dia', 'semana', 'periodo', 'date', 'mes'] },
  { key: 'impressions', label: 'Impresiones', patterns: ['impresion', 'exposicion', 'vistas anuncio'] },
  { key: 'visits', label: 'Visitas', patterns: ['visita', 'visits', 'sesiones', 'trafico'] },
  { key: 'conversion', label: 'Conversión (%)', patterns: ['conversion', 'tasa de conversion', 'cvr'] },
  { key: 'units', label: 'Unidades vendidas', patterns: ['unidad', 'cantidad de ventas', 'ventas concretadas', 'ordenes', 'pedidos', 'ventas'] },
  { key: 'grossSales', label: 'Venta bruta (CLP)', patterns: ['venta bruta', 'ventas brutas', 'ingresos brutos', 'facturacion', 'monto vendido', 'ingresos', 'total vendido', 'gmv'] },
  { key: 'avgTicket', label: 'Ticket promedio', patterns: ['ticket promedio', 'precio promedio', 'ticket medio'] },
  { key: 'claimsRate', label: 'Tasa de reclamos (%)', patterns: ['reclamo', 'tasa de reclamos'] },
  { key: 'cancelRate', label: 'Cancelaciones (%)', patterns: ['cancelacion', 'canceladas'] },
  { key: 'delayRate', label: 'Despachos con demora (%)', patterns: ['demora', 'despacho tardio', 'retraso'] },
  { key: 'responseMins', label: 'Tiempo respuesta (min)', patterns: ['tiempo de respuesta', 'respuesta'] },
  { key: 'adSpend', label: 'Inversión Ads (CLP)', patterns: ['inversion', 'gasto publicidad', 'costo ads', 'inversion ads'] },
  { key: 'adRevenue', label: 'Ingresos por Ads (CLP)', patterns: ['ingresos por product ads', 'ventas por ads', 'ingresos ads'] }
];

const PRODUCT_FIELDS = [
  { key: 'id', label: 'Código MLC / SKU', patterns: ['mlc', 'id de publicacion', 'codigo', 'sku', 'item id', 'id publicacion'] },
  { key: 'title', label: 'Título / Producto', patterns: ['titulo', 'publicacion', 'producto', 'nombre'] },
  { key: 'price', label: 'Precio (CLP)', patterns: ['precio unitario', 'precio', 'valor'] },
  { key: 'listingType', label: 'Tipo (Clásica/Premium)', patterns: ['tipo de publicacion', 'exposicion', 'publicacion tipo', 'tipo'] },
  { key: 'logistics', label: 'Envío / Logística', patterns: ['forma de envio', 'logistica', 'envio', 'fulfillment', 'tipo de envio'] },
  { key: 'impressions', label: 'Impresiones', patterns: ['impresion', 'exposicion'] },
  { key: 'visits', label: 'Visitas', patterns: ['visita', 'trafico'] },
  { key: 'conversion', label: 'Conversión (%)', patterns: ['conversion', 'tasa de conversion'] },
  { key: 'units', label: 'Unidades vendidas', patterns: ['unidad', 'cantidad', 'ventas concretadas', 'ventas'] },
  { key: 'grossSales', label: 'Venta bruta (CLP)', patterns: ['venta bruta', 'ventas brutas', 'ingresos', 'facturacion', 'monto'] },
  { key: 'stock', label: 'Stock disponible', patterns: ['stock', 'inventario', 'disponible'] },
  { key: 'claimsRate', label: 'Reclamos (% / cant)', patterns: ['reclamo'] },
  { key: 'adSpend', label: 'Inversión Ads (CLP)', patterns: ['inversion', 'gasto ads', 'costo publicidad'] },
  { key: 'adRevenue', label: 'Ventas por Ads (CLP)', patterns: ['ingresos ads', 'ventas ads', 'ventas por product ads'] },
  { key: 'installments', label: 'Cuotas sin interés', patterns: ['cuotas', 'meses sin interes', 'msi'] }
];

function detectHeaderAndRows(grid, fieldDefs) {
  if (!grid || grid.length < 2) {
    throw new Error('El archivo tiene menos de 2 filas con datos.');
  }
  let bestRowIdx = 0;
  let bestScore = -1;
  const scanLimit = Math.min(25, grid.length - 1);

  for (let i = 0; i < scanLimit; i++) {
    const row = grid[i];
    let score = 0;
    let nonEmpty = 0;
    for (const cell of row) {
      const norm = normalizeText(cell);
      if (!norm) continue;
      nonEmpty++;
      for (const def of fieldDefs) {
        if (def.patterns.some(p => norm.includes(p))) {
          score += 3;
          break;
        }
      }
    }
    if (nonEmpty >= 3) score += 1;
    if (score > bestScore) {
      bestScore = score;
      bestRowIdx = i;
    }
  }

  const rawHeaders = grid[bestRowIdx].map((h, idx) => {
    const s = String(h || '').trim();
    return s || `Columna ${idx + 1}`;
  });
  const dataRows = grid.slice(bestRowIdx + 1).filter(r =>
    r.some(cell => String(cell || '').trim() !== '')
  );

  // Auto-map fields cleanly without double-assigning exact columns
  const mapping = {};
  const usedColIdx = new Set();
  const normHeaders = rawHeaders.map(h => normalizeText(h));

  for (const def of fieldDefs) {
    let bestCol = -1;
    let bestMatchStrength = 0;
    for (let c = 0; c < normHeaders.length; c++) {
      if (usedColIdx.has(c)) continue;
      const h = normHeaders[c];
      for (let pIdx = 0; pIdx < def.patterns.length; pIdx++) {
        const p = def.patterns[pIdx];
        if (h === p) {
          const strength = 100 - pIdx;
          if (strength > bestMatchStrength) {
            bestMatchStrength = strength;
            bestCol = c;
          }
        } else if (h.includes(p)) {
          const strength = 50 - pIdx;
          if (strength > bestMatchStrength) {
            bestMatchStrength = strength;
            bestCol = c;
          }
        }
      }
    }
    if (bestCol !== -1) {
      mapping[def.key] = bestCol;
      usedColIdx.add(bestCol);
    } else {
      mapping[def.key] = -1;
    }
  }

  return { headers: rawHeaders, rows: dataRows, mapping };
}

/* =========================================================================
   FILE UPLOAD HANDLERS
   ========================================================================= */
function triggerFileInput(inputId) {
  const el = document.getElementById(inputId);
  if (el) el.click();
}

function handleDragOver(evt, kind) {
  evt.preventDefault();
  const card = document.getElementById(`dropzone-${kind}`);
  if (card) card.classList.add('is-dragover');
}

function handleDragLeave(evt, kind) {
  evt.preventDefault();
  const card = document.getElementById(`dropzone-${kind}`);
  if (card) card.classList.remove('is-dragover');
}

function handleDrop(evt, kind) {
  evt.preventDefault();
  const card = document.getElementById(`dropzone-${kind}`);
  if (card) card.classList.remove('is-dragover');
  const files = evt.dataTransfer ? evt.dataTransfer.files : null;
  if (files && files.length > 0) {
    processUploadedFile(files[0], kind);
  }
}

function handleFileSelect(evt, kind) {
  const files = evt.target ? evt.target.files : null;
  if (files && files.length > 0) {
    processUploadedFile(files[0], kind);
    evt.target.value = '';
  }
}

async function processUploadedFile(file, kind) {
  const errEl = document.getElementById(`error-${kind}`);
  const card = document.getElementById(`dropzone-${kind}`);
  const chip = document.getElementById(`status-chip-${kind}`);
  if (errEl) { errEl.classList.add('is-hidden'); errEl.textContent = ''; }
  if (card) { card.classList.remove('has-error', 'is-loaded'); }
  if (chip) { chip.className = 'chip chip-info'; chip.textContent = 'Procesando…'; }

  try {
    const grid = await parseUploadedFile(file);
    const fieldDefs = kind === 'business' ? BUSINESS_FIELDS : PRODUCT_FIELDS;
    const parsed = detectHeaderAndRows(grid, fieldDefs);

    // Guard against completely unrelated file
    const mappedCount = Object.values(parsed.mapping).filter(v => v >= 0).length;
    if (mappedCount < 2) {
      throw new Error(`Se detectaron ${parsed.rows.length} filas, pero menos de 2 columnas coinciden con un reporte de Mercado Libre. Verifica el archivo o usa "Ajustar columnas".`);
    }

    const payload = {
      fileName: file.name,
      headers: parsed.headers,
      rows: parsed.rows,
      mapping: parsed.mapping
    };

    if (kind === 'business') APP_STATE.businessRaw = payload;
    else APP_STATE.productsRaw = payload;

    APP_STATE.isSample = false;
    renderUploadStatus(kind);
    recomputeAndRenderAll();
    persistAppState();
  } catch (err) {
    if (card) card.classList.add('has-error');
    if (chip) { chip.className = 'chip chip-error'; chip.textContent = 'Error de lectura'; }
    if (errEl) {
      errEl.textContent = err && err.message ? err.message : 'No se pudo leer el archivo. Intenta exportarlo como .xlsx o .csv UTF-8.';
      errEl.classList.remove('is-hidden');
    }
  }
}

function renderUploadStatus(kind) {
  const data = kind === 'business' ? APP_STATE.businessRaw : APP_STATE.productsRaw;
  const card = document.getElementById(`dropzone-${kind}`);
  const chip = document.getElementById(`status-chip-${kind}`);
  const sumEl = document.getElementById(`summary-${kind}`);
  const mapBtn = document.getElementById(`btn-map-${kind}`);
  const errEl = document.getElementById(`error-${kind}`);

  if (errEl) errEl.classList.add('is-hidden');
  if (!data) {
    if (card) card.classList.remove('is-loaded', 'has-error');
    if (chip) { chip.className = 'chip chip-neutral'; chip.textContent = 'Pendiente'; }
    if (sumEl) sumEl.classList.add('is-hidden');
    if (mapBtn) mapBtn.classList.add('is-hidden');
    return;
  }

  if (card) card.classList.add('is-loaded');
  if (chip) {
    chip.className = 'chip chip-positive';
    chip.textContent = APP_STATE.isSample ? 'Ejemplo cargado' : 'Cargado';
  }
  if (sumEl) {
    const mappedCount = Object.values(data.mapping).filter(v => v >= 0).length;
    sumEl.innerHTML = `<span><strong>${escapeHtml(data.fileName)}</strong></span><span>${data.rows.length} filas · ${mappedCount} métricas mapeadas</span>`;
    sumEl.classList.remove('is-hidden');
  }
  if (mapBtn) mapBtn.classList.remove('is-hidden');
  renderMapperPanel(kind);
}

function toggleMapper(kind) {
  const el = document.getElementById(`mapper-${kind}`);
  if (!el) return;
  el.classList.toggle('is-hidden');
}

function renderMapperPanel(kind) {
  const el = document.getElementById(`mapper-${kind}`);
  const data = kind === 'business' ? APP_STATE.businessRaw : APP_STATE.productsRaw;
  if (!el || !data) return;

  const fieldDefs = kind === 'business' ? BUSINESS_FIELDS : PRODUCT_FIELDS;
  const optionsHtml = [`<option value="-1">— No incluido —</option>`]
    .concat(data.headers.map((h, i) => `<option value="${i}">${escapeHtml(h)}</option>`))
    .join('');

  let html = `<div class="dossier-meta">Mapeo de columnas detectado</div><div class="mapper-grid">`;
  for (const def of fieldDefs) {
    const current = data.mapping[def.key] !== undefined ? data.mapping[def.key] : -1;
    html += `
      <div class="field-group">
        <label class="field-label" for="map-${kind}-${def.key}">${escapeHtml(def.label)}</label>
        <select class="field-control" id="map-${kind}-${def.key}" style="height:36px; font-size:0.8125rem;" onchange="updateColumnMapping('${kind}', '${def.key}', this.value)">
          ${optionsHtml}
        </select>
      </div>
    `;
  }
  html += `</div>`;
  el.innerHTML = html;

  for (const def of fieldDefs) {
    const sel = document.getElementById(`map-${kind}-${def.key}`);
    if (sel) sel.value = String(data.mapping[def.key] !== undefined ? data.mapping[def.key] : -1);
  }
}

function updateColumnMapping(kind, fieldKey, colIdxStr) {
  const data = kind === 'business' ? APP_STATE.businessRaw : APP_STATE.productsRaw;
  if (!data) return;
  const nextIndex = parseInt(colIdxStr, 10);
  if (nextIndex >= 0) {
    for (const [otherField, index] of Object.entries(data.mapping)) {
      if (otherField !== fieldKey && index === nextIndex) {
        data.mapping[otherField] = -1;
        const select = document.getElementById(`map-${kind}-${otherField}`);
        if (select) select.value = '-1';
      }
    }
  }
  data.mapping[fieldKey] = nextIndex;
  recomputeAndRenderAll();
  persistAppState();
}

/* =========================================================================
   SAMPLE DATA FOR MERCADO LIBRE CHILE + EXCEL TEMPLATE DOWNLOAD
   ========================================================================= */
function loadChileSampleData() {
  APP_STATE.businessRaw = {
    fileName: `Resumen_desempeno_negocio_MLC_semana46.xlsx (Simulado)`,
    headers: [
      'Fecha', 'Impresiones', 'Visitas', 'Unidades vendidas', 'Ventas brutas (CLP)',
      'Tasa de conversión (%)', 'Ticket promedio (CLP)', 'Reclamos (%)',
      'Cancelaciones (%)', 'Despachos con demora (%)', 'Tiempo respuesta (min)',
      'Inversión Product Ads (CLP)', 'Ingresos Product Ads (CLP)'
    ],
    rows: [
      ['2026-11-13', 28400, 1420, 46, 1518000, '3,24%', 33000, '1,10%', '0,40%', '4,2%', 38, 42000, 294000],
      ['2026-11-14', 26900, 1380, 41, 1312000, '2,97%', 32000, '1,20%', '0,45%', '4,8%', 42, 41500, 270000],
      ['2026-11-15', 22100, 1110, 31, 961000, '2,79%', 31000, '1,15%', '0,42%', '5,0%', 55, 34000, 204000],
      ['2026-11-16', 24800, 1290, 39, 1248000, '3,02%', 32000, '1,18%', '0,40%', '5,1%', 48, 38000, 245000],
      ['2026-11-17', 33600, 1680, 62, 2108000, '3,69%', 34000, '1,25%', '0,55%', '6,2%', 34, 49000, 372000],
      ['2026-11-18', 35100, 1790, 64, 2144000, '3,58%', 33500, '1,30%', '0,58%', '7,1%', 36, 51000, 385000],
      ['2026-11-19', 31900, 1610, 52, 1690000, '3,23%', 32500, '1,32%', '0,60%', '7,5%', 41, 47500, 340000]
    ],
    mapping: {
      date: 0, impressions: 1, visits: 2, units: 3, grossSales: 4,
      conversion: 5, avgTicket: 6, claimsRate: 7, cancelRate: 8,
      delayRate: 9, responseMins: 10, adSpend: 11, adRevenue: 12
    }
  };

  APP_STATE.productsRaw = {
    fileName: `Resumen_desempeno_productos_MLC_semana46.xlsx (Simulado)`,
    headers: [
      'ID de publicación', 'Título', 'Precio (CLP)', 'Tipo de publicación', 'Forma de envío',
      'Impresiones', 'Visitas', 'Conversión (%)', 'Unidades', 'Ventas brutas (CLP)',
      'Stock', 'Reclamos (%)', 'Inversión Ads (CLP)', 'Ventas por Ads (CLP)', 'Cuotas sin interés'
    ],
    rows: [
      ['MLC21489012', 'Audífonos Bluetooth ANC Pro Cancelación Activa Carga Rápida', 49990, 'Premium', 'Full', 42800, 2140, '4,95%', 106, 5298940, 145, '0,6%', 115000, 920000, '12 cuotas'],
      ['MLC21489045', 'Smartwatch Deportivo AMOLED GPS Sumergible 5ATM', 64990, 'Clásica', 'Full', 31200, 1560, '3,78%', 59, 3834410, 82, '0,9%', 68000, 519000, '6 cuotas'],
      ['MLC21489110', 'Cargador GaN 65W USB-C Dual Carga Rápida Notebook Celular', 24990, 'Clásica', 'Full', 28900, 1490, '4,16%', 62, 1549380, 190, '0,4%', 42000, 325000, '6 cuotas'],
      ['MLC21489204', 'Lámpara Escritorio LED Brazo Articulado 3 Tonos Touch', 22990, 'Clásica', 'Colecta', 34500, 1690, '1,18%', 20, 459800, 64, '2,1%', 48000, 91960, '6 cuotas'],
      ['MLC21489312', 'Parlante Portátil Bluetooth IPX7 20W Bajos Reforzados', 34990, 'Clásica', 'Flex', 24600, 1210, '1,32%', 16, 559840, 28, '1,8%', 29000, 104970, '6 cuotas'],
      ['MLC21489408', 'Teclado Mecánico Inalámbrico 75% Hot-Swap Español', 54990, 'Clásica', 'Full', 7200, 390, '5,90%', 23, 1264770, 54, '0,3%', 0, 0, '6 cuotas'],
      ['MLC21489520', 'Soporte Aluminio Plegable Notebook Hasta 17 Pulgadas', 16990, 'Clásica', 'Flex', 14200, 680, '3,24%', 22, 373780, 95, '0,5%', 0, 0, '6 cuotas'],
      ['MLC21489601', 'Cable USB-C Mallado 2 Metros 100W PD Datos Alta Velocidad', 7990, 'Clásica', 'Colecta', 9800, 410, '2,93%', 12, 95880, 210, '0,8%', 0, 0, '6 cuotas'],
      ['MLC21489777', 'Hub USB-C 7 en 1 HDMI 4K Ethernet RJ45 Lector SD', 29990, 'Premium', 'Colecta', 5400, 290, '4,48%', 13, 389870, 11, '0,5%', 0, 0, '12 cuotas'],
      ['MLC21489890', 'Mouse Vertical Ergonómico Inalámbrico Recargable Silencioso', 18990, 'Clásica', 'Colecta', 11200, 420, '0,48%', 2, 37980, 35, '4,5%', 1000, 0, '6 cuotas']
    ],
    mapping: {
      id: 0, title: 1, price: 2, listingType: 3, logistics: 4,
      impressions: 5, visits: 6, conversion: 7, units: 8, grossSales: 9,
      stock: 10, claimsRate: 11, adSpend: 12, adRevenue: 13, installments: 14
    }
  };

  APP_STATE.isSample = true;
  APP_STATE.ui.completedActionIds = [];
  renderUploadStatus('business');
  renderUploadStatus('products');
  recomputeAndRenderAll();
  persistAppState();
}

function setAppNotice(message, isError) {
  const el = document.getElementById('app-status');
  if (!el) return;
  if (appNoticeTimer !== null) {
    window.clearTimeout(appNoticeTimer);
    appNoticeTimer = null;
  }
  el.textContent = message || '';
  el.classList.toggle('is-hidden', !message);
  el.classList.toggle('is-error', Boolean(message && isError));
  if (message && !isError) {
    appNoticeTimer = window.setTimeout(() => {
      el.textContent = '';
      el.classList.add('is-hidden');
      appNoticeTimer = null;
    }, 5000);
  }
}

function downloadBlobFile(blob, filename) {
  try {
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    link.style.display = 'none';
    document.body.appendChild(link);
    link.click();
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    setAppNotice(`Descarga iniciada: ${filename}`);
  } catch (err) {
    const details = err && err.message ? err.message : String(err);
    setAppNotice(`No se pudo descargar ${filename}: ${details}`, true);
  }
}

// Build an uncompressed Open XML ZIP archive without adding a workbook dependency.
const ZIP_CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let value = n;
    for (let bit = 0; bit < 8; bit++) {
      value = value & 1 ? 0xedb88320 ^ (value >>> 1) : value >>> 1;
    }
    table[n] = value >>> 0;
  }
  return table;
})();

function crc32(bytes) {
  let value = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    value = ZIP_CRC32_TABLE[(value ^ bytes[i]) & 0xff] ^ (value >>> 8);
  }
  return (value ^ 0xffffffff) >>> 0;
}

function joinByteArrays(parts) {
  const totalLength = parts.reduce((sum, part) => sum + part.length, 0);
  const result = new Uint8Array(totalLength);
  let offset = 0;
  for (const part of parts) {
    result.set(part, offset);
    offset += part.length;
  }
  return result;
}

function createZipArchive(files) {
  const encoder = new TextEncoder();
  const localRecords = [];
  const centralRecords = [];
  let localOffset = 0;
  const dosDate = 0x0021;

  for (const file of files) {
    const nameBytes = encoder.encode(file.name);
    const contentBytes = encoder.encode(file.content);
    const checksum = crc32(contentBytes);
    const localHeader = new Uint8Array(30 + nameBytes.length);
    const localView = new DataView(localHeader.buffer);
    localView.setUint32(0, 0x04034b50, true);
    localView.setUint16(4, 20, true);
    localView.setUint16(6, 0x0800, true);
    localView.setUint16(8, 0, true);
    localView.setUint16(10, 0, true);
    localView.setUint16(12, dosDate, true);
    localView.setUint32(14, checksum, true);
    localView.setUint32(18, contentBytes.length, true);
    localView.setUint32(22, contentBytes.length, true);
    localView.setUint16(26, nameBytes.length, true);
    localView.setUint16(28, 0, true);
    localHeader.set(nameBytes, 30);
    localRecords.push(localHeader, contentBytes);

    const centralHeader = new Uint8Array(46 + nameBytes.length);
    const centralView = new DataView(centralHeader.buffer);
    centralView.setUint32(0, 0x02014b50, true);
    centralView.setUint16(4, 20, true);
    centralView.setUint16(6, 20, true);
    centralView.setUint16(8, 0x0800, true);
    centralView.setUint16(10, 0, true);
    centralView.setUint16(12, 0, true);
    centralView.setUint16(14, dosDate, true);
    centralView.setUint32(16, checksum, true);
    centralView.setUint32(20, contentBytes.length, true);
    centralView.setUint32(24, contentBytes.length, true);
    centralView.setUint16(28, nameBytes.length, true);
    centralView.setUint16(30, 0, true);
    centralView.setUint16(32, 0, true);
    centralView.setUint16(34, 0, true);
    centralView.setUint16(36, 0, true);
    centralView.setUint32(38, 0, true);
    centralView.setUint32(42, localOffset, true);
    centralHeader.set(nameBytes, 46);
    centralRecords.push(centralHeader);
    localOffset += localHeader.length + contentBytes.length;
  }

  const centralDirectory = joinByteArrays(centralRecords);
  const endRecord = new Uint8Array(22);
  const endView = new DataView(endRecord.buffer);
  endView.setUint32(0, 0x06054b50, true);
  endView.setUint16(4, 0, true);
  endView.setUint16(6, 0, true);
  endView.setUint16(8, files.length, true);
  endView.setUint16(10, files.length, true);
  endView.setUint32(12, centralDirectory.length, true);
  endView.setUint32(16, localOffset, true);
  endView.setUint16(20, 0, true);

  return joinByteArrays([...localRecords, centralDirectory, endRecord]);
}

function escapeXml(value) {
  return String(value)
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function excelColumnName(index) {
  let value = index + 1;
  let name = '';
  while (value > 0) {
    const remainder = (value - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    value = Math.floor((value - 1) / 26);
  }
  return name;
}

function makeWorksheetXml(sheet) {
  const percentColumns = new Set(sheet.percentColumns || []);
  const rowsXml = sheet.rows.map((row, rowIndex) => {
    const cellsXml = row.map((value, colIndex) => {
      const ref = `${excelColumnName(colIndex)}${rowIndex + 1}`;
      const style = rowIndex === 0 ? ' s="2"' : percentColumns.has(colIndex) ? ' s="1"' : '';
      if (value === null || value === undefined || (typeof value === 'number' && !Number.isFinite(value))) {
        return `<c r="${ref}"${style}/>`;
      }
      if (typeof value === 'number') {
        return `<c r="${ref}"${style}><v>${value}</v></c>`;
      }
      if (typeof value === 'boolean') {
        return `<c r="${ref}" t="b"${style}><v>${value ? 1 : 0}</v></c>`;
      }
      return `<c r="${ref}" t="inlineStr"${style}><is><t xml:space="preserve">${escapeXml(value)}</t></is></c>`;
    }).join('');
    return `<row r="${rowIndex + 1}">${cellsXml}</row>`;
  }).join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>${rowsXml}</sheetData>
</worksheet>`;
}

function createXlsxBlob(sheets) {
  if (!Array.isArray(sheets) || sheets.length === 0) {
    throw new Error('El libro Excel debe contener al menos una hoja.');
  }

  const workbookSheets = sheets.map((sheet, index) => {
    const name = String(sheet.name || `Hoja ${index + 1}`)
      .replace(/\\/g, ' ')
      .replace(/\//g, ' ')
      .replace(/:/g, ' ')
      .replace(/\?/g, ' ')
      .replace(/\*/g, ' ')
      .replace(/\[/g, ' ')
      .replace(/\]/g, ' ')
      .slice(0, 31);
    return Object.assign({}, sheet, { name, rows: Array.isArray(sheet.rows) ? sheet.rows : [] });
  });

  const worksheetOverrides = workbookSheets.map((_, index) =>
    `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
  ).join('');
  const sheetRelationships = workbookSheets.map((_, index) =>
    `<Relationship Id="rId${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`
  ).join('');
  const workbookSheetNodes = workbookSheets.map((sheet, index) =>
    `<sheet name="${escapeXml(sheet.name)}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`
  ).join('');
  const files = [
    {
      name: '[Content_Types].xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${worksheetOverrides}
</Types>`
    },
    {
      name: '_rels/.rels',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
    },
    {
      name: 'xl/workbook.xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>${workbookSheetNodes}</sheets>
</workbook>`
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${sheetRelationships}
  <Relationship Id="rId${workbookSheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
    },
    {
      name: 'xl/styles.xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1"><numFmt numFmtId="164" formatCode="0.00&quot;%&quot;"/></numFmts>
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Calibri"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E5F"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="3">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`
    },
    ...workbookSheets.map((sheet, index) => ({
      name: `xl/worksheets/sheet${index + 1}.xml`,
      content: makeWorksheetXml(sheet)
    }))
  ];

  return new Blob([createZipArchive(files)], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
}

function downloadSampleTemplates() {
  const rows = [
    ['ID de publicación', 'Título', 'Precio (CLP)', 'Tipo de publicación', 'Forma de envío', 'Impresiones', 'Visitas', 'Conversión (%)', 'Unidades', 'Ventas brutas (CLP)', 'Stock', 'Reclamos (%)', 'Inversión Ads (CLP)', 'Ventas por Ads (CLP)', 'Cuotas sin interés'],
    ['MLC21489012', 'Audífonos Bluetooth ANC Pro', 49990, 'Premium', 'Full', 42800, 2140, 4.95, 106, 5298940, 145, 0.6, 115000, 920000, '12 cuotas'],
    ['MLC21489204', 'Lámpara Escritorio LED 3 Tonos', 22990, 'Clásica', 'Colecta', 34500, 1690, 1.18, 20, 459800, 64, 2.1, 48000, 91960, '6 cuotas']
  ];
  try {
    const workbook = createXlsxBlob([
      { name: 'Plantilla productos', rows, percentColumns: [7, 11] }
    ]);
    downloadBlobFile(workbook, 'plantilla_productos_ml_chile.xlsx');
  } catch (err) {
    const details = err && err.message ? err.message : String(err);
    setAppNotice(`No se pudo crear la plantilla Excel: ${details}`, true);
  }
}

/* =========================================================================
   CALIBRATION & ANALYTICS ENGINE
   ========================================================================= */
function onConfigChange() {
  const rep = document.getElementById('cfg-reputation');
  const comm = document.getElementById('cfg-commission');
  const iva = document.getElementById('cfg-iva-mode');
  const cogs = document.getElementById('cfg-cogs');
  const adsTarget = document.getElementById('cfg-ads-target');

  if (rep) APP_STATE.config.reputation = rep.value;
  if (comm) APP_STATE.config.commissionPct = Math.max(1, Math.min(35, Number(comm.value) || 14));
  if (iva) APP_STATE.config.ivaMode = iva.value;
  if (cogs) APP_STATE.config.cogsPct = Math.max(5, Math.min(90, Number(cogs.value) || 50));
  if (adsTarget) APP_STATE.config.adsMarginTargetPct = Math.max(3, Math.min(65, Number(adsTarget.value) || 22));

  updateRoasReadout();
  if (APP_STATE.businessRaw || APP_STATE.productsRaw) {
    recomputeAndRenderAll();
  }
  persistAppState();
}

function updateRoasReadout() {
  const el = document.getElementById('roas-breakeven-readout');
  const m = APP_STATE.config.adsMarginTargetPct / 100;
  const roas = m > 0 ? 1 / m : 0;
  if (el) {
    el.textContent = `${formatRoas(roas)} · ACOS ${formatPct(APP_STATE.config.adsMarginTargetPct, 1)}`;
  }
}

function getCell(row, idx) {
  if (idx === undefined || idx < 0 || idx >= row.length) return '';
  return row[idx];
}

function estimateChileUnitEconomics(sku) {
  const cfg = APP_STATE.config;
  const price = sku.price > 0 ? sku.price : (sku.units > 0 ? sku.revenue / sku.units : 25000);
  const isPremium = normalizeText(sku.listingType).includes('premium');
  const baseCommPct = isPremium ? Math.max(cfg.commissionPct + 4, 15) : cfg.commissionPct;
  const effectiveCommPct = cfg.ivaMode === 'add19' ? baseCommPct * 1.19 : baseCommPct;
  const commCost = price * (effectiveCommPct / 100);

  // Chile shipping tiers (<= 0.3 kg reference from official ML Chile tables)
  const repTiers =
    cfg.reputation === 'verde' ? CHILE_RULES.SHIPPING_TIERS_GREEN :
    cfg.reputation === 'amarilla' ? CHILE_RULES.SHIPPING_TIERS_YELLOW :
    CHILE_RULES.SHIPPING_TIERS_RED;

  let shippingCost = 0;
  let shippingNote = '';
  const isFlex = normalizeText(sku.logistics).includes('flex');

  if (price >= CHILE_RULES.FREE_SHIPPING_THRESHOLD) {
    shippingCost = repTiers.high;
    shippingNote = `Envío gratis obligatorio (≥ $19.990 CLP · rep. ${cfg.reputation})`;
  } else if (price >= 9990) {
    shippingCost = repTiers.mid;
    shippingNote = `Tramo $9.990–$19.989 CLP (sin envío gratis obligatorio)`;
  } else {
    shippingCost = repTiers.low;
    shippingNote = `Tramo ≤ $9.989 CLP (evaluar kit para diluir despacho)`;
  }

  if (isFlex && price < CHILE_RULES.FREE_SHIPPING_THRESHOLD) {
    shippingNote += ` · Flex bajo $19.990 aplica costo fijo (ML abona ~$2.890–$3.090)`;
  }

  const cogsCost = price * (cfg.cogsPct / 100);
  const netBeforeAds = price - commCost - shippingCost - cogsCost;
  const marginPct = price > 0 ? (netBeforeAds / price) * 100 : 0;
  const roasBreakeven = marginPct > 1 ? 100 / marginPct : Infinity;

  return {
    price,
    isPremium,
    effectiveCommPct,
    commCost,
    shippingCost,
    shippingNote,
    cogsCost,
    netBeforeAds,
    marginPct,
    roasBreakeven
  };
}

function runFullAnalysis() {
  const bRaw = APP_STATE.businessRaw;
  const pRaw = APP_STATE.productsRaw;

  // 1. Parse Business Time Series
  const series = [];
  let bImpr = 0, bVisits = 0, bUnits = 0, bSales = 0, bAdSpend = 0, bAdRev = 0;
  let claimsArr = [], cancelArr = [], delayArr = [], respArr = [];

  if (bRaw) {
    const m = bRaw.mapping;
    for (const row of bRaw.rows) {
      const dt = m.date >= 0 ? parseExcelOrTextDate(getCell(row, m.date)) : null;
      const impr = m.impressions >= 0 ? parseSmartNumber(getCell(row, m.impressions)) : NaN;
      const vis = m.visits >= 0 ? parseSmartNumber(getCell(row, m.visits)) : NaN;
      const uni = m.units >= 0 ? parseSmartNumber(getCell(row, m.units)) : NaN;
      const rev = m.grossSales >= 0 ? parseSmartNumber(getCell(row, m.grossSales)) : NaN;
      const conv = m.conversion >= 0 ? parseSmartNumber(getCell(row, m.conversion)) : NaN;
      const clm = m.claimsRate >= 0 ? parseSmartNumber(getCell(row, m.claimsRate)) : NaN;
      const cnc = m.cancelRate >= 0 ? parseSmartNumber(getCell(row, m.cancelRate)) : NaN;
      const dly = m.delayRate >= 0 ? parseSmartNumber(getCell(row, m.delayRate)) : NaN;
      const rsp = m.responseMins >= 0 ? parseSmartNumber(getCell(row, m.responseMins)) : NaN;
      const adsS = m.adSpend >= 0 ? parseSmartNumber(getCell(row, m.adSpend)) : NaN;
      const adsR = m.adRevenue >= 0 ? parseSmartNumber(getCell(row, m.adRevenue)) : NaN;

      if (!Number.isNaN(impr)) bImpr += impr;
      if (!Number.isNaN(vis)) bVisits += vis;
      if (!Number.isNaN(uni)) bUnits += uni;
      if (!Number.isNaN(rev)) bSales += rev;
      if (!Number.isNaN(adsS)) bAdSpend += adsS;
      if (!Number.isNaN(adsR)) bAdRev += adsR;

      if (!Number.isNaN(clm)) claimsArr.push(clm);
      if (!Number.isNaN(cnc)) cancelArr.push(cnc);
      if (!Number.isNaN(dly)) delayArr.push(dly);
      if (!Number.isNaN(rsp)) respArr.push(rsp);

      if (!Number.isNaN(vis) || !Number.isNaN(rev) || !Number.isNaN(uni)) {
        const calcConv = !Number.isNaN(conv) ? conv : (vis > 0 && !Number.isNaN(uni) ? (uni / vis) * 100 : 0);
        series.push({
          label: dt || `Fila ${series.length + 1}`,
          impressions: !Number.isNaN(impr) ? impr : 0,
          visits: !Number.isNaN(vis) ? vis : 0,
          units: !Number.isNaN(uni) ? uni : 0,
          revenue: !Number.isNaN(rev) ? rev : 0,
          conversion: calcConv
        });
      }
    }
  }

  // 2. Parse Products Catalog
  const skus = [];
  let pImpr = 0, pVisits = 0, pUnits = 0, pSales = 0, pAdSpend = 0, pAdRev = 0;

  if (pRaw) {
    const m = pRaw.mapping;
    pRaw.rows.forEach((row, idx) => {
      const title = m.title >= 0 ? String(getCell(row, m.title) || '').trim() : '';
      const idVal = m.id >= 0 ? String(getCell(row, m.id) || '').trim() : `SKU-${idx + 1}`;
      if (!title && !idVal) return;

      const priceRaw = m.price >= 0 ? parseSmartNumber(getCell(row, m.price)) : NaN;
      const impr = m.impressions >= 0 ? (parseSmartNumber(getCell(row, m.impressions)) || 0) : 0;
      const vis = m.visits >= 0 ? (parseSmartNumber(getCell(row, m.visits)) || 0) : 0;
      const uni = m.units >= 0 ? (parseSmartNumber(getCell(row, m.units)) || 0) : 0;
      let rev = m.grossSales >= 0 ? parseSmartNumber(getCell(row, m.grossSales)) : NaN;
      const price = !Number.isNaN(priceRaw) && priceRaw > 0 ? priceRaw : (!Number.isNaN(rev) && uni > 0 ? rev / uni : 0);
      if (Number.isNaN(rev)) rev = uni * price;

      const convRaw = m.conversion >= 0 ? parseSmartNumber(getCell(row, m.conversion)) : NaN;
      const conv = !Number.isNaN(convRaw) ? convRaw : (vis > 0 ? (uni / vis) * 100 : 0);

      const stock = m.stock >= 0 ? parseSmartNumber(getCell(row, m.stock)) : NaN;
      const claims = m.claimsRate >= 0 ? parseSmartNumber(getCell(row, m.claimsRate)) : NaN;
      if (!Number.isNaN(claims) && bRaw === null) claimsArr.push(claims);

      const adSpend = m.adSpend >= 0 ? (parseSmartNumber(getCell(row, m.adSpend)) || 0) : 0;
      const adRev = m.adRevenue >= 0 ? (parseSmartNumber(getCell(row, m.adRevenue)) || 0) : 0;

      const listingType = m.listingType >= 0 ? String(getCell(row, m.listingType) || 'Clásica') : 'Clásica';
      const logistics = m.logistics >= 0 ? String(getCell(row, m.logistics) || 'Colecta') : 'Colecta';
      const installments = m.installments >= 0 ? String(getCell(row, m.installments) || '') : '';

      pImpr += impr;
      pVisits += vis;
      pUnits += uni;
      pSales += rev;
      pAdSpend += adSpend;
      pAdRev += adRev;

      skus.push({
        uid: idVal || `ROW-${idx + 1}`,
        title: title || idVal || `Publicación ${idx + 1}`,
        price,
        listingType,
        logistics,
        installments,
        impressions: impr,
        visits: vis,
        conversion: conv,
        units: uni,
        revenue: rev,
        stock,
        claims,
        adSpend,
        adRevenue: adRev,
        share: 0,
        cohort: 'estable',
        reason: ''
      });
    });
  }

  // Reconcile Business vs Product totals
  const totals = {
    impressions: bImpr > 0 ? bImpr : pImpr,
    visits: bVisits > 0 ? bVisits : pVisits,
    units: bUnits > 0 ? bUnits : pUnits,
    grossSales: bSales > 0 ? bSales : pSales,
    adSpend: bAdSpend > 0 ? bAdSpend : pAdSpend,
    adRevenue: bAdRev > 0 ? bAdRev : pAdRev,
    sourceLabel: bRaw && pRaw ? 'Negocio + Productos' : bRaw ? 'Solo Negocio' : 'Solo Productos'
  };

  totals.ctr = totals.impressions > 0 ? (totals.visits / totals.impressions) * 100 : 0;
  totals.conversion = totals.visits > 0 ? (totals.units / totals.visits) * 100 : 0;
  totals.avgTicket = totals.units > 0 ? totals.grossSales / totals.units : 0;
  totals.adRoas = totals.adSpend > 0 ? totals.adRevenue / totals.adSpend : null;
  totals.adAcos = totals.adRevenue > 0 ? (totals.adSpend / totals.adRevenue) * 100 : null;

  // Operational health averages
  const avg = arr => arr.length ? arr.reduce((a, b) => a + b, 0) / arr.length : null;
  const health = {
    claimsPct: avg(claimsArr),
    cancelPct: avg(cancelArr),
    delayPct: avg(delayArr),
    responseMins: avg(respArr)
  };

  // Classify Products (Pareto 80/20 & Median Quadrant)
  const totalProdRev = skus.reduce((s, x) => s + x.revenue, 0);
  skus.sort((a, b) => b.revenue - a.revenue);

  const visitVals = skus.map(s => s.visits).filter(v => v > 0).sort((a, b) => a - b);
  const convVals = skus.map(s => s.conversion).filter(v => v >= 0).sort((a, b) => a - b);
  const medianVisits = visitVals.length ? visitVals[Math.floor(visitVals.length / 2)] : 0;
  const medianConv = convVals.length ? convVals[Math.floor(convVals.length / 2)] : 2.5;

  let cumRev = 0;
  let paretoCount = 0;
  for (const sku of skus) {
    sku.share = totalProdRev > 0 ? (sku.revenue / totalProdRev) * 100 : 0;
    const prevCumRatio = totalProdRev > 0 ? cumRev / totalProdRev : 1;
    cumRev += sku.revenue;
    const isParetoTop = prevCumRatio < 0.80 && sku.revenue > 0;
    if (isParetoTop) paretoCount++;

    sku.econ = estimateChileUnitEconomics(sku);

    const highClaims = !Number.isNaN(sku.claims) && sku.claims >= 1.5;
    const lowMargin = sku.econ.marginPct < 8;
    const badAds = sku.adSpend > 0 && sku.adRevenue < sku.adSpend * 2.5 && sku.conversion < medianConv;
    const lowStockTop = !Number.isNaN(sku.stock) && sku.stock < 15 && isParetoTop;

    if (highClaims || lowMargin || badAds || (sku.price > 0 && sku.price < CHILE_RULES.MIN_PRICE_CLP)) {
      sku.cohort = 'freno';
      const reasons = [];
      if (highClaims) reasons.push(`Reclamos ${formatPct(sku.claims, 1)}`);
      if (lowMargin) reasons.push(`Margen estrecho (${formatPct(sku.econ.marginPct, 1)})`);
      if (badAds) reasons.push(`Ads con bajo retorno`);
      if (sku.price > 0 && sku.price < CHILE_RULES.MIN_PRICE_CLP) reasons.push(`Bajo mínimo $1.100`);
      sku.reason = reasons.join(' · ');
    } else if (sku.visits >= medianVisits && sku.conversion < Math.max(medianConv * 0.78, 1.8)) {
      sku.cohort = 'fuga';
      sku.reason = `Tráfico alto (${formatInt(sku.visits)} vis.) con conversión baja (${formatPct(sku.conversion)})`;
    } else if (sku.visits < medianVisits && sku.conversion >= Math.max(medianConv, 2.8) && sku.units > 0) {
      sku.cohort = 'oportunidad';
      sku.reason = `Alta conversión (${formatPct(sku.conversion)}) pero baja exposición`;
    } else if (isParetoTop || (sku.visits >= medianVisits && sku.conversion >= medianConv)) {
      sku.cohort = 'impulsor';
      sku.reason = lowStockTop ? `Motor 80/20 · Stock bajo (${sku.stock} u.)` : `Motor 80/20 · Sostiene facturación`;
    } else {
      sku.cohort = 'estable';
      sku.reason = `Desempeño dentro de rango`;
    }
  }

  const paretoShareSkusPct = skus.length > 0 ? (paretoCount / skus.length) * 100 : 0;

  // Funnel Bottleneck Diagnosis
  let bottleneck = 'equilibrado';
  let bottleneckTitle = 'Embudo equilibrado';
  let bottleneckMsg = 'Tus tasas de paso entre impresiones, visitas y conversión mantienen una proporción saludable.';
  let bottleneckClass = 'is-positive';

  if (totals.impressions > 0 && totals.ctr < 3.0) {
    bottleneck = 'visibilidad';
    bottleneckTitle = 'Fuga en clic desde búsqueda (CTR bajo)';
    bottleneckMsg = `Solo ${formatPct(totals.ctr)} de las impresiones se convierten en visitas. El freno está antes de la publicación: revisa foto principal con fondo blanco, palabras clave en los primeros 60 caracteres del título y competitividad de precio/etiqueta Full.`;
    bottleneckClass = 'is-warning';
  } else if (totals.visits > 0 && totals.conversion < 2.2) {
    bottleneck = 'conversion';
    bottleneckTitle = 'Fuga dentro de la publicación (Conversión baja)';
    bottleneckMsg = `Tus publicaciones atraen tráfico (${formatInt(totals.visits)} visitas), pero convierten al ${formatPct(totals.conversion)}. Prioriza fichas técnicas, más fotos de uso, revisar el umbral de envío gratis ($19.990 CLP) y tiempo de despacho antes de subir presupuesto en Ads.`;
    bottleneckClass = 'is-error';
  } else if (totals.avgTicket > 0 && totals.avgTicket < CHILE_RULES.FREE_SHIPPING_THRESHOLD) {
    bottleneck = 'ticket';
    bottleneckTitle = 'Ticket promedio bajo el umbral de $19.990 CLP';
    bottleneckMsg = `Tu ticket promedio es ${formatCLP(totals.avgTicket)}. Debajo de $19.990 CLP aumenta la carga operativa por despacho; evalúa armar packs/combos para superar el umbral o proteger el margen usando Colecta/Full sin costo fijo.`;
    bottleneckClass = 'is-warning';
  }

  if (health.claimsPct !== null && health.claimsPct >= CHILE_RULES.REP_THRESHOLDS.claims.verde) {
    bottleneckClass = 'is-error';
    bottleneckTitle = 'Alerta prioritaria: Termómetro de reputación';
    bottleneckMsg = `La tasa de reclamos (${formatPct(health.claimsPct)}) supera el límite de 1,5% para Verde en Mercado Libre. Proteger la reputación es prioridad absoluta: perder el color Verde encarece cada envío obligatorio de $3.050 a $3.660 CLP.`;
  }

  // Generate Dynamic Prioritized Recommendations (5 Pillars)
  const recommendations = buildPrioritizedRecommendations({
    totals,
    health,
    skus,
    medianVisits,
    medianConv,
    bottleneck
  });

  return {
    totals,
    series,
    health,
    skus,
    medianVisits,
    medianConv,
    paretoCount,
    paretoShareSkusPct,
    bottleneck,
    bottleneckTitle,
    bottleneckMsg,
    bottleneckClass,
    recommendations
  };
}

function buildPrioritizedRecommendations(ctx) {
  const { totals, health, skus, medianConv } = ctx;
  const cfg = APP_STATE.config;
  const breakevenRoas = cfg.adsMarginTargetPct > 0 ? 100 / cfg.adsMarginTargetPct : 4.5;
  const recs = [];

  const fugas = skus.filter(s => s.cohort === 'fuga');
  const oportunidades = skus.filter(s => s.cohort === 'oportunidad');
  const impulsores = skus.filter(s => s.cohort === 'impulsor');
  const frenos = skus.filter(s => s.cohort === 'freno');
  const highTicketClasica = skus.filter(s =>
    s.price >= CHILE_RULES.INSTALLMENTS_TICKET_MIN &&
    !normalizeText(s.listingType).includes('premium') &&
    s.units > 0
  );
  const lowTicketFlex = skus.filter(s =>
    s.price > 0 &&
    s.price < CHILE_RULES.FREE_SHIPPING_THRESHOLD &&
    normalizeText(s.logistics).includes('flex')
  );
  const nonFullTop = impulsores.filter(s => !normalizeText(s.logistics).includes('full'));
  const lowPriceItems = skus.filter(s => s.price > 0 && s.price < 15000);
  const lowStockImpulsores = impulsores.filter(s => !Number.isNaN(s.stock) && s.stock < 20);

  // 1. CONVERSIÓN
  if (fugas.length > 0) {
    const names = fugas.slice(0, 3).map(s => `${s.uid} (${formatPct(s.conversion)})`).join(', ');
    recs.push({
      id: 'rec-conv-fugas',
      pillar: 'conversion',
      pillarLabel: '1. Conversión',
      priority: 'P1 Crítico',
      priorityTone: 'error',
      title: `Rescatar ${fugas.length} publicaciones con alto tráfico y baja conversión`,
      body: `Estas fichas reciben visitas por encima de tu mediana pero convierten debajo de ${formatPct(Math.max(medianConv * 0.78, 1.8))}. Antes de bajar precio o invertir más en Ads, audita por qué el comprador entra y no compra: compara tus 3 competidores directos en precio, cuotas y promesa de entrega.`,
      evidence: `SKUs detectados: ${names}`,
      mondayStep: `Lunes 09:00: Revisar preguntas sin responder y opiniones recientes en esas fichas; ajustar precio solo si el margen neto en Chile sigue positivo.`
    });
  } else {
    recs.push({
      id: 'rec-conv-bench',
      pillar: 'conversion',
      pillarLabel: '1. Conversión',
      priority: 'P2 Alto Impacto',
      priorityTone: 'warning',
      title: `Consolidar tasa de conversión global (${formatPct(totals.conversion)}) con pruebas A/B`,
      body: `El promedio general puede esconder diferencias por subcategoría. Compara tus publicaciones principales frente a los líderes de tu subcategoría en Mercado Libre Chile para detectar si te superan por entrega Full, pack o galería visual.`,
      evidence: `Conversión tienda: ${formatPct(totals.conversion)} · Ticket promedio: ${formatCLP(totals.avgTicket)}`,
      mondayStep: `Lunes: Seleccionar 2 publicaciones de la parte media y probar nueva primera foto + tabla de medidas en imagen 2.`
    });
  }

  if (totals.avgTicket > 0 && totals.avgTicket < CHILE_RULES.FREE_SHIPPING_THRESHOLD) {
    recs.push({
      id: 'rec-conv-umbral',
      pillar: 'conversion',
      pillarLabel: '1. Conversión',
      priority: 'P1 Crítico',
      priorityTone: 'error',
      title: `Superar el umbral psicológico de $19.990 CLP mediante packs o kits`,
      body: `Tu ticket promedio actual (${formatCLP(totals.avgTicket)}) está debajo de $19.990 CLP. Si bien en Chile bajo ese monto el envío gratis es opcional, armar kits de 2 unidades o agregar un accesorio eleva el ticket y desbloquea envío gratis obligatorio sin destruir el margen operativo.`,
      evidence: `Ticket promedio actual: ${formatCLP(totals.avgTicket)} vs Umbral $19.990 CLP`,
      mondayStep: `Martes: Crear variantes en pack de 2–3 unidades en los productos de mayor rotación por debajo de $15.000 CLP.`
    });
  }

  // 2. OPTIMIZACIÓN DE PUBLICACIONES
  recs.push({
    id: 'rec-pub-seo',
    pillar: 'publicaciones',
    pillarLabel: '2. Publicaciones',
    priority: totals.ctr < 3.5 ? 'P1 Crítico' : 'P2 Alto Impacto',
    priorityTone: totals.ctr < 3.5 ? 'error' : 'info',
    title: `Depurar títulos SEO (≤ 60 caracteres) y completar 100% de ficha técnica`,
    body: `En Chile, los productos con atributos claros (medida, compatibilidad, potencia) escalan rápido porque cada campo vacío en la ficha técnica te excluye de los filtros del buscador. Usa estructura Producto + Marca + Modelo + Característica sin palabras de relleno como "oferta".`,
    evidence: `CTR búsqueda actual: ${formatPct(totals.ctr)} · ${skus.length} publicaciones evaluadas`,
    mondayStep: `Lunes/Martes: Completar atributos faltantes en las 10 publicaciones con más impresiones y unificar variantes en una sola publicación.`
  });

  if (lowPriceItems.length > 0) {
    recs.push({
      id: 'rec-pub-kits',
      pillar: 'publicaciones',
      pillarLabel: '2. Publicaciones',
      priority: 'P3 Optimización',
      priorityTone: 'info',
      title: `Agrupar ${lowPriceItems.length} productos bajo $15.000 CLP en combos complementarios`,
      body: `Publicar ítems de ticket bajo por separado aumenta la carga operativa de empaque y despacho. Recuerda que el precio mínimo en Chile es $1.100 CLP y los packs mejoran tanto la rentabilidad por pedido como el posicionamiento.`,
      evidence: `Ejemplos: ${lowPriceItems.slice(0, 3).map(s => `${s.uid} (${formatCLP(s.price)})`).join(', ')}`,
      mondayStep: `Miércoles: Publicar combos "producto principal + accesorio" para capturar demanda sin entrar en guerra de precios.`
    });
  }

  // 3. CUOTAS SIN INTERÉS (CLÁSICA VS PREMIUM)
  if (highTicketClasica.length > 0) {
    const names = highTicketClasica.slice(0, 3).map(s => `${s.uid} (${formatCLP(s.price)})`).join(', ');
    recs.push({
      id: 'rec-cuotas-premium',
      pillar: 'cuotas',
      pillarLabel: '3. Cuotas sin interés',
      priority: 'P2 Alto Impacto',
      priorityTone: 'warning',
      title: `Evaluar paso a Premium (12 cuotas) en ${highTicketClasica.length} publicaciones de ticket ≥ $45.000 CLP`,
      body: `En Mercado Libre Chile la diferencia entre Clásica (8%–17%, 6 cuotas) y Premium (11%–21%, 12 cuotas) es de ~3 a 4 puntos porcentuales, mucho menor que en otros países. En tickets altos, ofrecer hasta 12 cuotas sin interés y mayor exposición suele compensar la comisión extra si tu margen bruto supera el 35%.`,
      evidence: `Candidatos en Clásica: ${names}`,
      mondayStep: `Martes: Simular en el Simulador de Costos oficial de ML Chile y migrar a Premium las fichas de ticket alto con buen margen.`
    });
  } else {
    recs.push({
      id: 'rec-cuotas-mix',
      pillar: 'cuotas',
      pillarLabel: '3. Cuotas sin interés',
      priority: 'P3 Optimización',
      priorityTone: 'info',
      title: `Mantener Clásica (8%–17%) en tickets bajos y reservar Premium (11%–21%) para ticket alto`,
      body: `Las publicaciones Clásicas en Chile ya incluyen hasta 6 cuotas sin interés con la comisión más baja. No pagues el diferencial de Premium en productos de bajo ticket o margen estrecho donde el comprador no prioriza 12 cuotas.`,
      evidence: `Comisión base configurada: ${cfg.commissionPct}% · IVA modo: ${cfg.ivaMode === 'add19' ? '+19% sobre comisión' : 'incluido'}`,
      mondayStep: `Jueves: Revisar en facturación que ninguna publicación de margen bajo esté pagando comisión Premium innecesariamente.`
    });
  }

  // 4. MERCADO ADS (PRODUCT ADS)
  if (cfg.reputation === 'roja') {
    recs.push({
      id: 'rec-ads-blocked',
      pillar: 'ads',
      pillarLabel: '4. Mercado Ads',
      priority: 'P1 Crítico',
      priorityTone: 'error',
      title: `Frenar inversión en Product Ads hasta recuperar reputación Amarilla o Verde`,
      body: `Mercado Libre exige reputación amarilla o superior para competir eficientemente en Product Ads. Con reputación naranja o roja pierdes subastas, pagas CPC más alto y pierdes descuentos de envío. Prioriza resolver reclamos y demoras primero.`,
      evidence: `Reputación configurada: Naranja/Roja`,
      mondayStep: `Lunes: Pausar campañas activas y concentrar esfuerzos en despachos a tiempo y cierre de reclamos.`
    });
  } else {
    if (oportunidades.length > 0) {
      recs.push({
        id: 'rec-ads-oportunidades',
        pillar: 'ads',
        pillarLabel: '4. Mercado Ads',
        priority: 'P1 Crítico',
        priorityTone: 'warning',
        title: `Activar Product Ads para ${oportunidades.length} "Oportunidades Ocultas" de alta conversión`,
        body: `Estas fichas ya demostraron convertir por encima de la mediana (${formatPct(medianConv)}) pero tienen pocas impresiones. Son los mejores candidatos para pautar: agrupa por franja de margen y fija un ROAS objetivo superior a tu equilibrio (${formatRoas(breakevenRoas)}).`,
        evidence: `Candidatos: ${oportunidades.slice(0, 3).map(s => `${s.uid} (${formatPct(s.conversion)})`).join(', ')}`,
        mondayStep: `Lunes: Sumar estos SKUs a una campaña manual con ROAS objetivo ≥ ${formatRoas(breakevenRoas)} y dejar correr 30 días de aprendizaje.`
      });
    }
    if (frenos.some(f => f.adSpend > 0) || fugas.some(f => f.adSpend > 0)) {
      const badAdSkus = skus.filter(s => (s.cohort === 'freno' || s.cohort === 'fuga') && s.adSpend > 0);
      recs.push({
        id: 'rec-ads-cut',
        pillar: 'ads',
        pillarLabel: '4. Mercado Ads',
        priority: 'P1 Crítico',
        priorityTone: 'error',
        title: `Pausar anuncios individuales en ${badAdSkus.length} fichas que queman pauta sin convertir`,
        body: `Product Ads no corrige una ficha que no convierte: pagar clics hacia publicaciones con baja conversión o margen insuficiente solo agranda la pérdida. Pausa el anuncio puntual (no la campaña completa para no ensuciar los 30 días de aprendizaje) y recuerda evaluar con ventana de 14 días.`,
        evidence: `Inversión en fichas con fuga/freno: ${formatCLP(badAdSkus.reduce((a, b) => a + b.adSpend, 0))}`,
        mondayStep: `Lunes: Pausar únicamente esos anuncios dentro de Product Ads y validar si tus ventas totales orgánicas caen o se mantienen.`
      });
    } else {
      recs.push({
        id: 'rec-ads-roas',
        pillar: 'ads',
        pillarLabel: '4. Mercado Ads',
        priority: 'P2 Alto Impacto',
        priorityTone: 'info',
        title: `Separar campañas de Product Ads por franja de margen (ROAS equilibrio ${formatRoas(breakevenRoas)})`,
        body: `Desde el cambio oficial de ACOS a ROAS objetivo, mezclar accesorios de margen alto con equipos de margen bajo en una sola campaña distorsiona la puja. Crea campañas distintas por rentabilidad y monitorea ventas totales (con y sin Ads) para evitar canibalización orgánica.`,
        evidence: `ROAS tienda: ${totals.adRoas ? formatRoas(totals.adRoas) : 'Sin dato Ads'} · ROAS equilibrio config.: ${formatRoas(breakevenRoas)}`,
        mondayStep: `Miércoles: Auditar reportes de Product Ads de hace 2 semanas (por ventana de atribución de 14 días) y ajustar ROAS objetivo.`
      });
    }
  }

  // 5. LOGÍSTICA FLEX / FULL Y SALUD OPERATIVA
  if (nonFullTop.length > 0) {
    recs.push({
      id: 'rec-log-full',
      pillar: 'logistica',
      pillarLabel: '5. Logística Flex / Full',
      priority: 'P2 Alto Impacto',
      priorityTone: 'warning',
      title: `Enviar a bodega Full los ${nonFullTop.length} productos Top 80/20 que aún despachan fuera de Full`,
      body: `En Chile, cuando la categoría permite Full, la velocidad de entrega define la conversión más que el precio y mejora tu posicionamiento orgánico. Reserva Full solo para alta rotación (evita baja rotación para no pagar almacenamiento prolongado).`,
      evidence: `Top 80/20 sin Full: ${nonFullTop.slice(0, 3).map(s => `${s.uid} (${s.logistics})`).join(', ')}`,
      mondayStep: `Martes: Programar envío a Full con stock mínimo para 30 días de cobertura en estos SKUs líderes.`
    });
  }

  if (lowTicketFlex.length > 0) {
    recs.push({
      id: 'rec-log-flex',
      pillar: 'logistica',
      pillarLabel: '5. Logística Flex / Full',
      priority: 'P2 Alto Impacto',
      priorityTone: 'warning',
      title: `Verificar costo fijo en ${lowTicketFlex.length} publicaciones Flex bajo $19.990 CLP`,
      body: `Según la documentación vigente para Chile, bajo $19.990 CLP las ventas con Flex o envío propio sí pagan costo fijo por unidad (mientras que Colecta, Centros de Envío o Full no tienen costo fijo). Aunque ML te abona entre $2.890 y $3.090 CLP según zona, verifica el cargo neto en el simulador.`,
      evidence: `SKUs Flex < $19.990: ${lowTicketFlex.slice(0, 3).map(s => `${s.uid} (${formatCLP(s.price)})`).join(', ')}`,
      mondayStep: `Jueves: Cotejar el reporte de facturación de estas ventas Flex contra Colecta/Full para elegir el canal más rentable.`
    });
  }

  if (lowStockImpulsores.length > 0 || (health.cancelPct !== null && health.cancelPct >= 0.5)) {
    recs.push({
      id: 'rec-log-stock',
      pillar: 'logistica',
      pillarLabel: '5. Logística Flex / Full',
      priority: 'P1 Crítico',
      priorityTone: 'error',
      title: `Blindar stock mínimo y despacho en el día para proteger el termómetro Verde`,
      body: `Cancelar una venta por quiebre de stock penaliza severamente el algoritmo y la reputación (meta < 0,5% MercadoLíder / < 1% Verde). Además, caer a Amarilla sube el costo de envío gratis obligatorio en Chile (ej. de $3.050 a $3.660 CLP).`,
      evidence: `SKUs líderes con stock < 20 u.: ${lowStockImpulsores.length} · Cancelaciones: ${health.cancelPct !== null ? formatPct(health.cancelPct) : 'Sin dato'}`,
      mondayStep: `Lunes 08:30: Reponer inventario crítico de los impulsores y automatizar alertas de stock mínimo antes de sincronizar otros canales.`
    });
  } else {
    recs.push({
      id: 'rec-log-health',
      pillar: 'logistica',
      pillarLabel: '5. Logística Flex / Full',
      priority: 'P3 Optimización',
      priorityTone: 'positive',
      title: `Mantener disciplina de despacho en el día (Lead Time) y atención bajo 60 minutos`,
      body: `Las ventas en verde oscuro requieren mantener reclamos < 1,5% (< 1% MercadoLíder) y demoras < 10%. Responde preguntas preventa en menos de 1 hora para capturar intención de compra inmediata y evitar reclamos por dudas técnicas no resueltas.`,
      evidence: `Reclamos: ${health.claimsPct !== null ? formatPct(health.claimsPct) : 'N/D'} · Demoras: ${health.delayPct !== null ? formatPct(health.delayPct) : 'N/D'}`,
      mondayStep: `Diario: Revisar módulo Posventa antes de las 14:00 hrs para resolver cualquier caso antes de su vencimiento hábil.`
    });
  }

  return recs;
}

/* =========================================================================
   RENDERING PIPELINE
   ========================================================================= */
function recomputeAndRenderAll() {
  const hasData = Boolean(APP_STATE.businessRaw || APP_STATE.productsRaw);
  const emptyEl = document.getElementById('empty-state-section');
  const dashEl = document.getElementById('dashboard-content');
  const exportBtn = document.getElementById('btn-export-analytics');
  const uploadDetails = document.getElementById('upload-details');

  if (!hasData) {
    currentAnalysis = null;
    if (uploadDetails) {
      uploadDetails.open = true;
      uploadDetails.dataset.autoCollapsed = 'false';
    }
    if (emptyEl) emptyEl.classList.remove('is-hidden');
    if (dashEl) dashEl.classList.add('is-hidden');
    if (exportBtn) exportBtn.disabled = true;
    updateHeaderStatusBadges(null);
    return;
  }

  currentAnalysis = runFullAnalysis();
  if (uploadDetails && APP_STATE.businessRaw && APP_STATE.productsRaw && uploadDetails.dataset.autoCollapsed !== 'true') {
    uploadDetails.open = false;
    uploadDetails.dataset.autoCollapsed = 'true';
  }
  if (emptyEl) emptyEl.classList.add('is-hidden');
  if (dashEl) dashEl.classList.remove('is-hidden');
  if (exportBtn) exportBtn.disabled = false;

  // Default select top product for inspector if none selected
  if (!APP_STATE.ui.selectedSkuId && currentAnalysis.skus.length > 0) {
    const firstInteresting = currentAnalysis.skus.find(s => s.cohort === 'fuga') || currentAnalysis.skus[0];
    APP_STATE.ui.selectedSkuId = firstInteresting.uid;
  }

  updateHeaderStatusBadges(currentAnalysis);
  renderHeroKpis(currentAnalysis);
  renderFunnelPanel(currentAnalysis);
  renderTrendChart(currentAnalysis);
  renderOperationalHealth(currentAnalysis);
  renderProductCohorts(currentAnalysis);
  renderScatterChart(currentAnalysis);
  renderProductsTable(currentAnalysis);
  renderSkuInspector(currentAnalysis);
  renderRecommendations(currentAnalysis);

  if (window.lucide && typeof window.lucide.createIcons === 'function') {
    window.lucide.createIcons();
  }
}

function updateHeaderStatusBadges(analysis) {
  const modeEl = document.getElementById('badge-dataset-mode');
  const periodEl = document.getElementById('badge-period-info');
  const skuEl = document.getElementById('badge-sku-count');

  if (!analysis) {
    if (modeEl) { modeEl.className = 'chip chip-neutral'; modeEl.textContent = 'Sin datos cargados'; }
    if (periodEl) periodEl.classList.add('is-hidden');
    if (skuEl) skuEl.classList.add('is-hidden');
    return;
  }

  if (modeEl) {
    modeEl.className = APP_STATE.isSample ? 'chip chip-warning' : 'chip chip-positive';
    modeEl.textContent = APP_STATE.isSample ? 'Modo ejemplo ML Chile' : `Datos reales (${analysis.totals.sourceLabel})`;
  }
  if (periodEl) {
    periodEl.classList.remove('is-hidden');
    periodEl.className = 'chip chip-info';
    if (analysis.series.length >= 2) {
      periodEl.textContent = `${analysis.series[0].label} → ${analysis.series[analysis.series.length - 1].label} (${analysis.series.length} reg.)`;
    } else {
      periodEl.textContent = analysis.series.length === 1 ? analysis.series[0].label : 'Corte de catálogo cargado';
    }
  }
  if (skuEl) {
    skuEl.classList.remove('is-hidden');
    skuEl.className = 'chip chip-neutral';
    skuEl.textContent = `${analysis.skus.length} publicaciones analizadas`;
  }
}

function renderHeroKpis(analysis) {
  const grid = document.getElementById('kpi-hero-grid');
  if (!grid) return;
  const t = analysis.totals;

  const convTone = t.conversion >= 3.0 ? 'chip-positive' : t.conversion >= 2.0 ? 'chip-info' : 'chip-error';
  const convText = t.conversion >= 3.0 ? 'Conversión saludable' : t.conversion >= 2.0 ? 'Rango intermedio' : 'Conversión baja (<2%)';

  const ticketAbove = t.avgTicket >= CHILE_RULES.FREE_SHIPPING_THRESHOLD;
  const ticketChipClass = ticketAbove ? 'chip-positive' : 'chip-warning';
  const ticketChipText = ticketAbove ? 'Sobre umbral $19.990' : 'Bajo umbral $19.990';

  const cards = [
    {
      label: 'Impresiones',
      value: formatInt(t.impressions),
      sub: `<span class="chip chip-neutral">CTR a visitas: ${formatPct(t.ctr)}</span>`,
      cls: ''
    },
    {
      label: 'Visitas Totales',
      value: formatInt(t.visits),
      sub: `<span>Tráfico a publicaciones</span>`,
      cls: ''
    },
    {
      label: 'Tasa de Conversión',
      value: formatPct(t.conversion),
      sub: `<span class="chip ${convTone}">${convText}</span>`,
      cls: t.conversion < 2.0 ? 'is-alert' : 'is-highlight'
    },
    {
      label: 'Unidades Vendidas',
      value: formatInt(t.units),
      sub: t.adRoas ? `<span class="chip chip-info">ROAS Ads: ${formatRoas(t.adRoas)}</span>` : `<span>Volumen del período</span>`,
      cls: ''
    },
    {
      label: 'Venta Bruta (CLP)',
      value: formatCLP(t.grossSales),
      sub: `<span>Ingresos brutos marketplace</span>`,
      cls: 'is-highlight'
    },
    {
      label: 'Ticket Promedio',
      value: formatCLP(t.avgTicket),
      sub: `<span class="chip ${ticketChipClass}">${ticketChipText}</span>`,
      cls: !ticketAbove && t.avgTicket > 0 ? 'is-alert' : ''
    }
  ];

  grid.innerHTML = cards.map(c => `
    <div class="kpi-card ${c.cls}">
      <div class="kpi-label">${escapeHtml(c.label)}</div>
      <div class="kpi-value">${escapeHtml(c.value)}</div>
      <div class="kpi-sub">${c.sub}</div>
    </div>
  `).join('');

  const srcBadge = document.getElementById('funnel-source-badge');
  if (srcBadge) srcBadge.textContent = `Fuente: ${t.sourceLabel}`;
}

function renderFunnelPanel(analysis) {
  const container = document.getElementById('funnel-stages-container');
  const diagBox = document.getElementById('funnel-diagnosis-text');
  const chip = document.getElementById('bottleneck-chip');
  if (!container || !diagBox || !chip) return;

  const t = analysis.totals;
  const maxImpr = Math.max(t.impressions, t.visits, 1);
  const visitsPct = t.impressions > 0 ? Math.min(100, (t.visits / maxImpr) * 100) : 100;
  const convBarPct = t.visits > 0 ? Math.min(100, Math.max(4, t.conversion * 4)) : 0; // scaled visually for readability
  const estNetMarginPct = Math.max(0, 100 - APP_STATE.config.commissionPct - APP_STATE.config.cogsPct - 10);

  const steps = [
    {
      name: '1. Impresiones',
      width: 100,
      val: formatInt(t.impressions),
      tone: analysis.bottleneck === 'visibilidad' ? 'is-bottleneck' : ''
    },
    {
      name: `2. Visitas (CTR ${formatPct(t.ctr, 1)})`,
      width: Math.max(8, visitsPct),
      val: formatInt(t.visits),
      tone: analysis.bottleneck === 'visibilidad' ? 'is-bottleneck' : ''
    },
    {
      name: `3. Unidades (Conv. ${formatPct(t.conversion)})`,
      width: Math.max(6, convBarPct),
      val: formatInt(t.units),
      tone: analysis.bottleneck === 'conversion' ? 'is-bottleneck' : 'is-strong'
    },
    {
      name: `4. Venta Bruta`,
      width: Math.max(12, estNetMarginPct + 25),
      val: formatCLP(t.grossSales),
      tone: analysis.bottleneck === 'ticket' ? 'is-bottleneck' : 'is-strong'
    }
  ];

  container.innerHTML = steps.map(s => `
    <div class="funnel-step">
      <div class="funnel-step-name">${escapeHtml(s.name)}</div>
      <div class="funnel-bar-track">
        <div class="funnel-bar-fill ${s.tone}" style="width: ${s.width.toFixed(1)}%;"></div>
      </div>
      <div class="funnel-step-val">${escapeHtml(s.val)}</div>
    </div>
  `).join('');

  chip.className = `chip ${
    analysis.bottleneckClass === 'is-error' ? 'chip-error' :
    analysis.bottleneckClass === 'is-warning' ? 'chip-warning' : 'chip-positive'
  }`;
  chip.textContent = analysis.bottleneckTitle;

  diagBox.className = `funnel-diagnosis-banner ${analysis.bottleneckClass}`;
  diagBox.innerHTML = `<strong>Diagnóstico automático:</strong> ${escapeHtml(analysis.bottleneckMsg)}`;
}

function setTrendMode(mode) {
  APP_STATE.ui.trendMode = mode;
  const btnSales = document.getElementById('trend-btn-sales');
  const btnConv = document.getElementById('trend-btn-conv');
  if (btnSales) btnSales.classList.toggle('is-active', mode === 'sales');
  if (btnConv) btnConv.classList.toggle('is-active', mode === 'conv');
  if (currentAnalysis) renderTrendChart(currentAnalysis);
  schedulePersistAppState();
}

function renderTrendChart(analysis) {
  const canvas = document.getElementById('chart-trend');
  const titleEl = document.getElementById('trend-chart-title');
  const subEl = document.getElementById('trend-chart-subtitle');
  if (!canvas || typeof Chart === 'undefined') return;

  if (trendChartInstance) {
    trendChartInstance.destroy();
    trendChartInstance = null;
  }

  const c1 = getCssToken('--data-1');
  const c2 = getCssToken('--data-2');
  const c3 = getCssToken('--data-3');
  const gridColor = getCssToken('--outline-variant');
  const labelColor = getCssToken('--on-surface-variant');

  const hasSeries = analysis.series.length > 0;
  const labels = hasSeries
    ? analysis.series.map(d => d.label)
    : analysis.skus.slice(0, 8).map(s => s.uid);

  if (titleEl) {
    titleEl.textContent = hasSeries
      ? (APP_STATE.ui.trendMode === 'sales' ? 'Evolución diaria de Venta Bruta y Visitas' : 'Evolución diaria de Conversión % y Unidades')
      : 'Top 8 Publicaciones por Venta Bruta';
  }
  if (subEl) {
    subEl.textContent = hasSeries ? 'Serie temporal del Resumen de Negocio' : 'Basado en el Resumen de Productos (sin archivo de Negocio)';
  }

  let datasets = [];
  let scales = {};

  if (!hasSeries) {
    const top8 = analysis.skus.slice(0, 8);
    datasets = [{
      type: 'bar',
      label: 'Venta Bruta (CLP)',
      data: top8.map(s => s.revenue),
      backgroundColor: c1
    }];
    scales = {
      x: { grid: { display: false }, ticks: { color: labelColor } },
      y: { grid: { color: gridColor }, ticks: { color: labelColor } }
    };
  } else if (APP_STATE.ui.trendMode === 'sales') {
    datasets = [
      {
        type: 'bar',
        label: 'Venta Bruta (CLP)',
        data: analysis.series.map(d => d.revenue),
        backgroundColor: c1,
        yAxisID: 'y'
      },
      {
        type: 'line',
        label: 'Visitas',
        data: analysis.series.map(d => d.visits),
        borderColor: c2,
        backgroundColor: c2,
        borderWidth: 2,
        tension: 0.2,
        pointRadius: 3,
        yAxisID: 'y1'
      }
    ];
    scales = {
      x: { grid: { display: false }, ticks: { color: labelColor } },
      y: {
        position: 'left',
        grid: { color: gridColor },
        ticks: {
          color: labelColor,
          callback: v => '$' + Math.round(v / 1000) + 'k'
        }
      },
      y1: {
        position: 'right',
        grid: { display: false },
        ticks: { color: labelColor }
      }
    };
  } else {
    datasets = [
      {
        type: 'line',
        label: 'Conversión (%)',
        data: analysis.series.map(d => Number(d.conversion.toFixed(2))),
        borderColor: c3,
        backgroundColor: c3,
        borderWidth: 2.5,
        tension: 0.25,
        pointRadius: 3.5,
        yAxisID: 'y'
      },
      {
        type: 'bar',
        label: 'Unidades',
        data: analysis.series.map(d => d.units),
        backgroundColor: getCssToken('--data-context'),
        yAxisID: 'y1'
      }
    ];
    scales = {
      x: { grid: { display: false }, ticks: { color: labelColor } },
      y: {
        position: 'left',
        grid: { color: gridColor },
        ticks: { color: labelColor, callback: v => v + '%' }
      },
      y1: {
        position: 'right',
        grid: { display: false },
        ticks: { color: labelColor }
      }
    };
  }

  trendChartInstance = new Chart(canvas.getContext('2d'), {
    data: { labels, datasets },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      plugins: {
        legend: {
          position: 'top',
          align: 'start',
          labels: { boxWidth: 12, usePointStyle: false, color: labelColor }
        }
      },
      scales
    }
  });
}

function renderOperationalHealth(analysis) {
  const grid = document.getElementById('operational-health-grid');
  if (!grid) return;
  const h = analysis.health;

  const buildMeter = (title, val, unit, liderMax, verdeMax, warnMax, helper) => {
    if (val === null || val === undefined || Number.isNaN(val)) {
      return `
        <div class="health-meter-card">
          <div class="health-top">
            <span class="kpi-label">${escapeHtml(title)}</span>
            <span class="chip chip-neutral">Sin columna</span>
          </div>
          <div class="kpi-value" style="font-size: 1.35rem;">N/D</div>
          <div class="section-note" style="font-size: 0.8rem;">${escapeHtml(helper)}</div>
        </div>
      `;
    }
    let chipCls = 'chip-positive';
    let chipText = val <= liderMax ? 'Nivel MercadoLíder' : 'Rango Verde';
    let barCls = '';
    if (val > warnMax) {
      chipCls = 'chip-error'; chipText = 'Crítico (Riesgo baja color)'; barCls = 'is-danger';
    } else if (val > verdeMax) {
      chipCls = 'chip-warning'; chipText = 'Alerta (Riesgo Amarillo)'; barCls = 'is-warn';
    }
    const widthPct = Math.min(100, Math.max(5, (val / Math.max(warnMax * 1.3, 1)) * 100));
    return `
      <div class="health-meter-card">
        <div class="health-top">
          <span class="kpi-label">${escapeHtml(title)}</span>
          <span class="chip ${chipCls}">${escapeHtml(chipText)}</span>
        </div>
        <div class="kpi-value" style="font-size: 1.5rem;">${unit === '%' ? formatPct(val) : Math.round(val) + ' min'}</div>
        <div class="health-bar-bg">
          <div class="health-bar-fill ${barCls}" style="width: ${widthPct.toFixed(1)}%;"></div>
        </div>
        <div class="section-note" style="font-size: 0.8rem;">${escapeHtml(helper)}</div>
      </div>
    `;
  };

  const shippingDiff = CHILE_RULES.SHIPPING_TIERS_YELLOW.high - CHILE_RULES.SHIPPING_TIERS_GREEN.high;
  const cards = [
    buildMeter(
      'Tasa de Reclamos',
      h.claimsPct,
      '%',
      CHILE_RULES.REP_THRESHOLDS.claims.lider,
      CHILE_RULES.REP_THRESHOLDS.claims.verde,
      CHILE_RULES.REP_THRESHOLDS.claims.amarilla,
      `Tope Verde: <1,5% · MercadoLíder: <1,0%. Bajar a Amarilla sube el envío ≥$19.990 en +${formatCLP(shippingDiff)}/u.`
    ),
    buildMeter(
      'Cancelaciones del Vendedor',
      h.cancelPct,
      '%',
      CHILE_RULES.REP_THRESHOLDS.cancellations.lider,
      CHILE_RULES.REP_THRESHOLDS.cancellations.verde,
      CHILE_RULES.REP_THRESHOLDS.cancellations.amarilla,
      `Tope Verde: <1,0% · MercadoLíder: <0,5%. Causa principal: quiebre de stock sin sincronizar.`
    ),
    buildMeter(
      'Despachos con Demora',
      h.delayPct,
      '%',
      CHILE_RULES.REP_THRESHOLDS.delays.lider,
      CHILE_RULES.REP_THRESHOLDS.delays.verde,
      CHILE_RULES.REP_THRESHOLDS.delays.amarilla,
      `Tope Verde: <10% · MercadoLíder: <8%. Despachar en el día protege el filtro "Llega hoy/mañana".`
    ),
    buildMeter(
      'Tiempo de Respuesta Preventa',
      h.responseMins,
      'min',
      30,
      60,
      120,
      `Meta operativa: <60 min en horario hábil. Responde rápido para sostener conversión y evitar reclamos.`
    )
  ];

  grid.innerHTML = cards.join('');
}

function renderProductCohorts(analysis) {
  const grid = document.getElementById('cohort-cards-grid');
  const paretoStat = document.getElementById('pareto-headline-stat');
  if (!grid) return;

  if (paretoStat) {
    paretoStat.textContent = `${analysis.paretoCount} de ${analysis.skus.length} SKUs (${formatPct(analysis.paretoShareSkusPct, 0)}) concentran el 80% de la venta`;
  }

  const counts = {
    impulsor: analysis.skus.filter(s => s.cohort === 'impulsor'),
    fuga: analysis.skus.filter(s => s.cohort === 'fuga'),
    oportunidad: analysis.skus.filter(s => s.cohort === 'oportunidad'),
    freno: analysis.skus.filter(s => s.cohort === 'freno')
  };

  const defs = [
    {
      key: 'impulsor',
      title: 'Impulsores Core (80/20)',
      chipCls: 'chip-positive',
      desc: 'Sostienen tu facturación. Proteger stock, Full y ROAS.'
    },
    {
      key: 'fuga',
      title: 'Fugas de Conversión',
      chipCls: 'chip-warning',
      desc: 'Visitas altas, conversión baja. Optimizar ficha antes de pautar.'
    },
    {
      key: 'oportunidad',
      title: 'Oportunidades Ocultas',
      chipCls: 'chip-info',
      desc: 'Alta conversión, poco tráfico. Candidatos ideales para Product Ads.'
    },
    {
      key: 'freno',
      title: 'Frenos y Riesgo',
      chipCls: 'chip-error',
      desc: 'Reclamos, margen crítico o pauta sin retorno.'
    }
  ];

  grid.innerHTML = defs.map(d => {
    const list = counts[d.key];
    const rev = list.reduce((a, b) => a + b.revenue, 0);
    const isSel = APP_STATE.ui.productFilter === d.key;
    return `
      <button type="button" class="cohort-card ${isSel ? 'is-selected' : ''}" onclick="setProductFilter('${d.key}')">
        <div style="display:flex; justify-content:space-between; align-items:center; width:100%;">
          <span class="chip ${d.chipCls}">${list.length} SKUs</span>
          <span class="dossier-meta">${formatCLP(rev)}</span>
        </div>
        <div style="font-family:var(--font-headline); font-weight:600; font-size:1.0625rem; margin-top:4px;">${escapeHtml(d.title)}</div>
        <div style="font-size:0.8125rem; color:var(--on-surface-variant);">${escapeHtml(d.desc)}</div>
      </button>
    `;
  }).join('');
}

function renderScatterChart(analysis) {
  const canvas = document.getElementById('chart-scatter');
  const splitEl = document.getElementById('products-analytics-split');
  if (!canvas || typeof Chart === 'undefined') return;

  if (scatterChartInstance) {
    scatterChartInstance.destroy();
    scatterChartInstance = null;
  }

  if (!analysis.skus.length) {
    if (splitEl) splitEl.classList.add('is-hidden');
    return;
  }
  if (splitEl) splitEl.classList.remove('is-hidden');

  const colors = {
    impulsor: getCssToken('--data-3'),
    fuga: getCssToken('--data-2'),
    oportunidad: getCssToken('--data-1'),
    freno: getCssToken('--data-4'),
    estable: getCssToken('--data-context')
  };
  const labelColor = getCssToken('--on-surface-variant');
  const gridColor = getCssToken('--outline-variant');

  const maxRev = Math.max(...analysis.skus.map(s => s.revenue), 1);

  const makePoints = cohortKey => analysis.skus
    .filter(s => s.cohort === cohortKey)
    .map(s => ({
      x: s.visits,
      y: Number(s.conversion.toFixed(2)),
      r: Math.max(5, Math.min(20, 5 + Math.sqrt(s.revenue / maxRev) * 15)),
      sku: s
    }));

  const datasets = [
    { label: 'Impulsores 80/20', data: makePoints('impulsor'), backgroundColor: colors.impulsor },
    { label: 'Fugas de conversión', data: makePoints('fuga'), backgroundColor: colors.fuga },
    { label: 'Oportunidades Ads', data: makePoints('oportunidad'), backgroundColor: colors.oportunidad },
    { label: 'Frenos / Riesgo', data: makePoints('freno'), backgroundColor: colors.freno },
    { label: 'Estables', data: makePoints('estable'), backgroundColor: colors.estable }
  ].filter(ds => ds.data.length > 0);

  scatterChartInstance = new Chart(canvas.getContext('2d'), {
    type: 'bubble',
    data: { datasets },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      onClick: (_evt, elements) => {
        if (elements && elements.length > 0) {
          const el = elements[0];
          const pt = datasets[el.datasetIndex].data[el.index];
          if (pt && pt.sku) {
            selectSkuForInspector(pt.sku.uid);
          }
        }
      },
      plugins: {
        legend: {
          position: 'top',
          align: 'start',
          labels: { boxWidth: 11, color: labelColor }
        },
        tooltip: {
          callbacks: {
            label: ctx => {
              const s = ctx.raw.sku;
              return `${s.uid}: ${formatInt(s.visits)} vis. | ${formatPct(s.conversion)} conv. | ${formatCLP(s.revenue)}`;
            }
          }
        }
      },
      scales: {
        x: {
          title: { display: true, text: 'Visitas semanales', color: labelColor },
          grid: { color: gridColor },
          ticks: { color: labelColor }
        },
        y: {
          title: { display: true, text: 'Conversión (%)', color: labelColor },
          grid: { color: gridColor },
          ticks: { color: labelColor, callback: v => v + '%' }
        }
      }
    }
  });
}

function setProductFilter(filterKey) {
  APP_STATE.ui.productFilter = filterKey;
  const pills = document.querySelectorAll('#table-filter-pills .filter-pill');
  const keys = ['all', 'impulsor', 'fuga', 'oportunidad', 'freno', 'under19990'];
  pills.forEach((p, idx) => p.classList.toggle('is-active', keys[idx] === filterKey));
  if (currentAnalysis) {
    renderProductCohorts(currentAnalysis);
    renderProductsTable(currentAnalysis);
  }
  schedulePersistAppState();
}

function onSkuSearch(val) {
  APP_STATE.ui.searchQuery = val || '';
  if (currentAnalysis) renderProductsTable(currentAnalysis);
  schedulePersistAppState();
}

function sortProducts(key) {
  if (APP_STATE.ui.sortKey === key) {
    APP_STATE.ui.sortDir = APP_STATE.ui.sortDir === 'desc' ? 'asc' : 'desc';
  } else {
    APP_STATE.ui.sortKey = key;
    APP_STATE.ui.sortDir = 'desc';
  }
  const tableHeaders = document.querySelectorAll('.table-scroll thead th');
  const sortKeys = ['title', 'logistics', 'price', 'impressions', 'visits', 'conversion', 'units', 'revenue', 'share', 'cohort'];
  tableHeaders.forEach(header => {
    header.removeAttribute('aria-sort');
  });
  const selectedIndex = sortKeys.indexOf(key);
  if (selectedIndex >= 0 && tableHeaders[selectedIndex]) {
    tableHeaders[selectedIndex].setAttribute(
      'aria-sort',
      APP_STATE.ui.sortDir === 'asc' ? 'ascending' : 'descending'
    );
  }
  if (currentAnalysis) renderProductsTable(currentAnalysis);
  schedulePersistAppState();
}

function renderProductsTable(analysis) {
  const tbody = document.getElementById('products-table-body');
  if (!tbody) return;

  if (!analysis.skus.length) {
    tbody.innerHTML = `<tr><td colspan="10" style="text-align:center; padding: var(--space-lg); color: var(--on-surface-variant);">Carga el archivo <strong>Resumen de desempeño de productos</strong> arriba para auditar tus publicaciones SKU por SKU.</td></tr>`;
    return;
  }

  const q = normalizeText(APP_STATE.ui.searchQuery);
  const filter = APP_STATE.ui.productFilter;

  let list = analysis.skus.filter(s => {
    if (filter === 'under19990' && !(s.price > 0 && s.price < CHILE_RULES.FREE_SHIPPING_THRESHOLD)) return false;
    if (filter !== 'all' && filter !== 'under19990' && s.cohort !== filter) return false;
    if (q) {
      const hay = normalizeText(`${s.uid} ${s.title} ${s.logistics} ${s.listingType}`);
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  const key = APP_STATE.ui.sortKey;
  const dir = APP_STATE.ui.sortDir === 'asc' ? 1 : -1;
  list.sort((a, b) => {
    const va = a[key];
    const vb = b[key];
    if (typeof va === 'string') return va.localeCompare(vb) * dir;
    return ((Number(va) || 0) - (Number(vb) || 0)) * dir;
  });

  const cohortBadges = {
    impulsor: `<span class="chip chip-positive">Impulsor 80/20</span>`,
    fuga: `<span class="chip chip-warning">Fuga conv.</span>`,
    oportunidad: `<span class="chip chip-info">Oportunidad</span>`,
    freno: `<span class="chip chip-error">Freno / Riesgo</span>`,
    estable: `<span class="chip chip-neutral">Estable</span>`
  };

  if (!list.length) {
    tbody.innerHTML = `<tr><td colspan="10" style="text-align:center; padding: var(--space-lg); color: var(--on-surface-variant);">No hay publicaciones que coincidan con este filtro o búsqueda.</td></tr>`;
    return;
  }

  tbody.innerHTML = list.map(s => {
    const isSelected = APP_STATE.ui.selectedSkuId === s.uid;
    return `
      <tr class="${isSelected ? 'is-row-active' : ''}" data-sku-id="${escapeHtml(s.uid)}" tabindex="0" role="button" aria-selected="${isSelected ? 'true' : 'false'}" aria-label="Seleccionar publicación ${escapeHtml(s.title)}">
        <td class="sku-title-cell">
          <div class="sku-title-main">${escapeHtml(s.title)}</div>
          <div class="sku-meta-line">${escapeHtml(s.uid)}${!Number.isNaN(s.stock) ? ` · Stock: ${formatInt(s.stock)} u.` : ''}</div>
        </td>
        <td>
          <div>${escapeHtml(s.logistics)}</div>
          <div class="sku-meta-line">${escapeHtml(s.listingType)}</div>
        </td>
        <td class="num">${formatCLP(s.price)}</td>
        <td class="num">${formatInt(s.impressions)}</td>
        <td class="num">${formatInt(s.visits)}</td>
        <td class="num">${formatPct(s.conversion)}</td>
        <td class="num">${formatInt(s.units)}</td>
        <td class="num">${formatCLP(s.revenue)}</td>
        <td class="num">${formatPct(s.share, 1)}</td>
        <td>
          ${cohortBadges[s.cohort] || cohortBadges.estable}
          <div class="sku-meta-line">${escapeHtml(s.reason)}</div>
        </td>
      </tr>
    `;
  }).join('');
}

function selectSkuForInspector(uid) {
  APP_STATE.ui.selectedSkuId = uid;
  if (currentAnalysis) {
    renderProductsTable(currentAnalysis);
    renderSkuInspector(currentAnalysis);
  }
  schedulePersistAppState();
}

function renderSkuInspector(analysis) {
  const titleEl = document.getElementById('inspector-title');
  const bodyEl = document.getElementById('inspector-body');
  if (!titleEl || !bodyEl) return;

  const sku = analysis.skus.find(s => s.uid === APP_STATE.ui.selectedSkuId) || analysis.skus[0];
  if (!sku) {
    titleEl.textContent = 'Sin publicaciones cargadas';
    bodyEl.innerHTML = `<p class="section-note">Sube tu archivo de desempeño de productos para auditar márgenes por SKU.</p>`;
    return;
  }

  const ec = sku.econ;
  titleEl.textContent = sku.title;

  const netTone = ec.netBeforeAds > 0 ? 'var(--positive)' : 'var(--error)';
  const adRoasActual = sku.adSpend > 0 ? sku.adRevenue / sku.adSpend : null;

  bodyEl.innerHTML = `
    <div class="status-badges">
      <span class="chip chip-neutral">${escapeHtml(sku.uid)}</span>
      <span class="chip chip-info">${escapeHtml(sku.listingType)} · ${escapeHtml(sku.logistics)}</span>
      ${sku.price < CHILE_RULES.FREE_SHIPPING_THRESHOLD ? '<span class="chip chip-warning">Bajo umbral $19.990</span>' : '<span class="chip chip-positive">Envío gratis obligatorio</span>'}
    </div>

    <div>
      <div class="econ-row"><span>Precio de venta unitario</span><span class="econ-val">${formatCLP(ec.price)}</span></div>
      <div class="econ-row"><span>− Comisión estimada (${formatPct(ec.effectiveCommPct, 1)})</span><span class="econ-val">−${formatCLP(ec.commCost)}</span></div>
      <div class="econ-row"><span>− Costo envío ref. (≤0,3 kg)</span><span class="econ-val">−${formatCLP(ec.shippingCost)}</span></div>
      <div class="econ-row"><span>− Costo producto + empaque (${APP_STATE.config.cogsPct}%)</span><span class="econ-val">−${formatCLP(ec.cogsCost)}</span></div>
      <div class="econ-row is-total">
        <span>Contribución antes de Ads</span>
        <span class="econ-val" style="color: ${netTone};">${formatCLP(ec.netBeforeAds)} (${formatPct(ec.marginPct, 1)})</span>
      </div>
    </div>

    <div class="aside-box" style="padding: var(--space-sm) var(--space-md);">
      <div class="dossier-meta">Regla Ads & Logística Chile</div>
      <p style="margin: var(--space-xs) 0 0 0; font-size: 0.8125rem; color: var(--on-surface);">
        <strong>ROAS de equilibrio del SKU:</strong> ${formatRoas(ec.roasBreakeven)}
        ${adRoasActual !== null ? ` · <strong>ROAS actual en reporte:</strong> ${formatRoas(adRoasActual)}` : ''}
      </p>
      <p style="margin: var(--space-xs) 0 0 0; font-size: 0.8rem; color: var(--on-surface-variant);">
        ${escapeHtml(ec.shippingNote)}.
      </p>
    </div>
  `;
}

/* =========================================================================
   RECOMMENDATIONS ROADMAP & CHECKLIST PERSISTENCE
   ========================================================================= */
function setPillarFilter(pillar) {
  APP_STATE.ui.pillarFilter = pillar;
  const pills = document.querySelectorAll('#pillar-filter-tabs .filter-pill');
  const keys = ['all', 'conversion', 'publicaciones', 'cuotas', 'ads', 'logistica'];
  pills.forEach((p, idx) => p.classList.toggle('is-active', keys[idx] === pillar));
  if (currentAnalysis) renderRecommendations(currentAnalysis);
  schedulePersistAppState();
}

function toggleActionCompleted(actionId) {
  const idx = APP_STATE.ui.completedActionIds.indexOf(actionId);
  if (idx === -1) APP_STATE.ui.completedActionIds.push(actionId);
  else APP_STATE.ui.completedActionIds.splice(idx, 1);

  if (currentAnalysis) renderRecommendations(currentAnalysis);
  persistAppState();
}

function renderRecommendations(analysis) {
  const grid = document.getElementById('recommendations-grid');
  const progText = document.getElementById('roadmap-progress-text');
  const progFill = document.getElementById('roadmap-progress-fill');
  const progBar = document.getElementById('roadmap-progressbar');
  if (!grid) return;

  const allRecs = analysis.recommendations;
  const doneSet = new Set(APP_STATE.ui.completedActionIds);
  const doneCount = allRecs.filter(r => doneSet.has(r.id)).length;
  const pct = allRecs.length ? Math.round((doneCount / allRecs.length) * 100) : 0;

  if (progText) progText.textContent = `${doneCount} de ${allRecs.length} acciones completadas (${pct}%)`;
  if (progFill) progFill.style.width = `${pct}%`;
  if (progBar) progBar.setAttribute('aria-valuenow', String(pct));

  const filtered = APP_STATE.ui.pillarFilter === 'all'
    ? allRecs
    : allRecs.filter(r => r.pillar === APP_STATE.ui.pillarFilter);

  const toneMap = {
    error: 'chip-error',
    warning: 'chip-warning',
    info: 'chip-info',
    positive: 'chip-positive'
  };

  grid.innerHTML = filtered.map(r => {
    const isDone = doneSet.has(r.id);
    return `
      <article class="action-card ${isDone ? 'is-done' : ''}">
        <div class="action-card-top">
          <label class="action-check-label">
            <input type="checkbox" class="action-checkbox" ${isDone ? 'checked' : ''} onchange="toggleActionCompleted('${escapeHtml(r.id)}')">
            <h3 class="action-card-title">${escapeHtml(r.title)}</h3>
          </label>
          <span class="chip ${toneMap[r.priorityTone] || 'chip-neutral'}">${escapeHtml(r.priority)}</span>
        </div>
        <p class="action-card-body">${escapeHtml(r.body)}</p>
        <div class="action-evidence">${escapeHtml(r.evidence)}</div>
        <div class="action-footer">
          <span class="chip chip-neutral">${escapeHtml(r.pillarLabel)}</span>
          <span style="font-size: 0.8rem; color: var(--secondary); font-weight: 600;">${escapeHtml(r.mondayStep)}</span>
        </div>
      </article>
    `;
  }).join('');
}

function exportAnalyticsExcel() {
  if (!currentAnalysis) return;

  const analysis = currentAnalysis;
  const doneSet = new Set(APP_STATE.ui.completedActionIds);
  const totals = analysis.totals;
  const seriesPeriod = analysis.series.length > 1
    ? `${analysis.series[0].label} - ${analysis.series[analysis.series.length - 1].label}`
    : analysis.series.length === 1 ? analysis.series[0].label : 'Corte de catálogo';
  const summaryRows = [
    ['Indicador', 'Valor', 'Unidad'],
    ['Fuente de datos', totals.sourceLabel, ''],
    ['Período', seriesPeriod, ''],
    ['Publicaciones analizadas', analysis.skus.length, ''],
    ['Impresiones', totals.impressions, ''],
    ['Visitas', totals.visits, ''],
    ['CTR', totals.ctr, '%'],
    ['Unidades vendidas', totals.units, ''],
    ['Venta bruta', totals.grossSales, 'CLP'],
    ['Conversión', totals.conversion, '%'],
    ['Ticket promedio', totals.avgTicket, 'CLP'],
    ['Inversión Ads', totals.adSpend, 'CLP'],
    ['Ingresos Ads', totals.adRevenue, 'CLP'],
    ['ROAS Ads', totals.adRoas, 'x'],
    ['ACOS Ads', totals.adAcos, '%'],
    ['Reclamos', analysis.health.claimsPct, '%'],
    ['Cancelaciones', analysis.health.cancelPct, '%'],
    ['Despachos con demora', analysis.health.delayPct, '%'],
    ['Tiempo de respuesta', analysis.health.responseMins, 'min'],
    ['Cuello de botella', analysis.bottleneckTitle, ''],
    ['Diagnóstico', analysis.bottleneckMsg, ''],
    ['Publicaciones que generan 80% de ventas', analysis.paretoCount, '']
  ];
  const productRows = [
    ['ID de publicación', 'Título', 'Precio (CLP)', 'Tipo', 'Logística', 'Impresiones', 'Visitas', 'Conversión (%)', 'Unidades', 'Venta bruta (CLP)', 'Participación (%)', 'Stock', 'Reclamos (%)', 'Inversión Ads (CLP)', 'Ingresos Ads (CLP)', 'Contribución antes de Ads (CLP)', 'Margen (%)', 'ROAS de equilibrio', 'Cohorte', 'Diagnóstico']
  ];
  const products = analysis.skus.slice().sort((a, b) => b.revenue - a.revenue);
  for (const sku of products) {
    productRows.push([
      sku.uid,
      sku.title,
      sku.price,
      sku.listingType,
      sku.logistics,
      sku.impressions,
      sku.visits,
      sku.conversion,
      sku.units,
      sku.revenue,
      sku.share,
      Number.isFinite(sku.stock) ? sku.stock : null,
      Number.isFinite(sku.claims) ? sku.claims : null,
      sku.adSpend,
      sku.adRevenue,
      sku.econ.netBeforeAds,
      sku.econ.marginPct,
      Number.isFinite(sku.econ.roasBreakeven) ? sku.econ.roasBreakeven : null,
      sku.cohort,
      sku.reason
    ]);
  }
  const recommendationRows = [
    ['Prioridad', 'Pilar', 'Estado', 'Acción recomendada', 'Evidencia detectada', 'Paso de ejecución']
  ];
  for (const recommendation of analysis.recommendations) {
    recommendationRows.push([
      recommendation.priority,
      recommendation.pillarLabel,
      doneSet.has(recommendation.id) ? 'Completada' : 'Pendiente',
      recommendation.title,
      recommendation.evidence,
      recommendation.mondayStep
    ]);
  }

  try {
    const workbook = createXlsxBlob([
      { name: 'Resumen', rows: summaryRows },
      { name: 'Publicaciones', rows: productRows, percentColumns: [7, 10, 12, 16] },
      { name: 'Recomendaciones', rows: recommendationRows }
    ]);
    downloadBlobFile(workbook, 'analitica_recomendaciones_ml_chile.xlsx');
  } catch (err) {
    const details = err && err.message ? err.message : String(err);
    setAppNotice(`No se pudo crear el archivo Excel: ${details}`, true);
  }
}

function exportAnalyticsPdf() {
  if (!currentAnalysis) {
    setAppNotice('Carga reportes o el ejemplo semanal antes de generar el PDF.', true);
    return;
  }

  const previousUi = {
    productFilter: APP_STATE.ui.productFilter,
    pillarFilter: APP_STATE.ui.pillarFilter,
    searchQuery: APP_STATE.ui.searchQuery
  };
  const originalTitle = document.title;
  let restored = false;
  let printFallbackTimer = null;

  const restoreDashboard = () => {
    if (restored) return;
    restored = true;
    if (printFallbackTimer !== null) {
      window.clearTimeout(printFallbackTimer);
      printFallbackTimer = null;
    }
    Object.assign(APP_STATE.ui, previousUi);
    document.title = originalTitle;
    syncControlsFromState();
    renderProductCohorts(currentAnalysis);
    renderProductsTable(currentAnalysis);
    renderRecommendations(currentAnalysis);
    setAppNotice('');
    window.removeEventListener('afterprint', restoreDashboard);
  };

  APP_STATE.ui.productFilter = 'all';
  APP_STATE.ui.pillarFilter = 'all';
  APP_STATE.ui.searchQuery = '';
  syncControlsFromState();
  renderProductCohorts(currentAnalysis);
  renderProductsTable(currentAnalysis);
  renderRecommendations(currentAnalysis);
  document.title = 'Analitica y recomendaciones Mercado Libre Chile';
  window.addEventListener('afterprint', restoreDashboard);

  try {
    setAppNotice('En el diálogo de impresión, elige “Guardar como PDF”.');
    window.print();
    printFallbackTimer = window.setTimeout(restoreDashboard, 30000);
  } catch (err) {
    restoreDashboard();
    const details = err && err.message ? err.message : String(err);
    setAppNotice(`No se pudo abrir la impresión del reporte: ${details}`, true);
  }
}

/* =========================================================================
   RESET & GEMINI NOTEBOOK SHIM API PERSISTENCE
   ========================================================================= */
function handleResetSession(btn) {
  if (btn && btn.dataset.armed !== 'true') {
    btn.dataset.armed = 'true';
    btn.textContent = 'Confirmar reinicio';
    setTimeout(() => {
      if (btn && btn.dataset.armed === 'true') {
        btn.dataset.armed = 'false';
        btn.innerHTML = `<i data-lucide="rotate-ccw" aria-hidden="true" width="16" height="16"></i> Limpiar sesión`;
        if (window.lucide) window.lucide.createIcons();
      }
    }, 4000);
    return;
  }
  if (btn) {
    btn.dataset.armed = 'false';
    btn.innerHTML = `<i data-lucide="rotate-ccw" aria-hidden="true" width="16" height="16"></i> Limpiar sesión`;
  }

  APP_STATE.businessRaw = null;
  APP_STATE.productsRaw = null;
  APP_STATE.config = Object.assign({}, DEFAULT_CONFIG);
  APP_STATE.ui = Object.assign({}, DEFAULT_UI_STATE);
  APP_STATE.isSample = false;

  const ib = document.getElementById('input-business');
  const ip = document.getElementById('input-products');
  if (ib) ib.value = '';
  if (ip) ip.value = '';

  syncControlsFromState();
  renderUploadStatus('business');
  renderUploadStatus('products');
  recomputeAndRenderAll();
  persistAppState();
  if (window.lucide) window.lucide.createIcons();
}

async function persistAppState() {
  const savedState = {
    businessRaw: APP_STATE.businessRaw,
    productsRaw: APP_STATE.productsRaw,
    config: APP_STATE.config,
    ui: APP_STATE.ui,
    isSample: APP_STATE.isSample
  };
  let localError = null;
  let notebookError = null;
  let notebookSaved = false;

  try {
    window.localStorage.setItem(APP_STATE_STORAGE_KEY, JSON.stringify(savedState));
  } catch (err) {
    localError = err;
  }

  if (window.notebookAppApi && typeof window.notebookAppApi.setAppState === 'function') {
    try {
      await window.notebookAppApi.setAppState(savedState);
      notebookSaved = true;
    } catch (err) {
      notebookError = err;
    }
  }

  if (localError && !notebookSaved) {
    const details = localError.message || localError;
    setAppNotice(`No se pudieron guardar los cambios en este navegador${notebookError ? ' ni en Notebook' : ''}: ${details}`, true);
  } else if (localError) {
    setAppNotice('Los cambios se guardaron en Notebook, pero no en el almacenamiento local del navegador.');
  } else if (notebookError) {
    setAppNotice(`Cambios guardados en este navegador, pero no se sincronizaron con Notebook: ${notebookError.message || notebookError}`);
  } else {
    setAppNotice('');
  }
}

function schedulePersistAppState() {
  if (persistTimer !== null) window.clearTimeout(persistTimer);
  persistTimer = window.setTimeout(() => {
    persistTimer = null;
    persistAppState();
  }, 250);
}

function syncControlsFromState() {
  const rep = document.getElementById('cfg-reputation');
  const comm = document.getElementById('cfg-commission');
  const iva = document.getElementById('cfg-iva-mode');
  const cogs = document.getElementById('cfg-cogs');
  const adsTarget = document.getElementById('cfg-ads-target');
  const search = document.getElementById('sku-search-input');

  if (rep) rep.value = APP_STATE.config.reputation;
  if (comm) comm.value = String(APP_STATE.config.commissionPct);
  if (iva) iva.value = APP_STATE.config.ivaMode;
  if (cogs) cogs.value = String(APP_STATE.config.cogsPct);
  if (adsTarget) adsTarget.value = String(APP_STATE.config.adsMarginTargetPct);
  if (search) search.value = APP_STATE.ui.searchQuery;

  const productKeys = ['all', 'impulsor', 'fuga', 'oportunidad', 'freno', 'under19990'];
  document.querySelectorAll('#table-filter-pills .filter-pill').forEach((pill, idx) => {
    pill.classList.toggle('is-active', productKeys[idx] === APP_STATE.ui.productFilter);
  });
  const pillarKeys = ['all', 'conversion', 'publicaciones', 'cuotas', 'ads', 'logistica'];
  document.querySelectorAll('#pillar-filter-tabs .filter-pill').forEach((pill, idx) => {
    pill.classList.toggle('is-active', pillarKeys[idx] === APP_STATE.ui.pillarFilter);
  });
  const btnSales = document.getElementById('trend-btn-sales');
  const btnConv = document.getElementById('trend-btn-conv');
  if (btnSales) btnSales.classList.toggle('is-active', APP_STATE.ui.trendMode === 'sales');
  if (btnConv) btnConv.classList.toggle('is-active', APP_STATE.ui.trendMode === 'conv');
  updateRoasReadout();
}

async function initApp() {
  // Set friendly Friday header date in Spanish
  const dateEl = document.getElementById('current-friday-label');
  if (dateEl) {
    const now = new Date();
    const formatted = now.toLocaleDateString('es-CL', { weekday: 'long', day: 'numeric', month: 'short', year: 'numeric' });
    dateEl.textContent = formatted.toUpperCase();
  }

  let saved = null;
  let notebookLoadError = null;
  if (window.notebookAppApi && typeof window.notebookAppApi.getAppState === 'function') {
    try {
      saved = await window.notebookAppApi.getAppState();
    } catch (err) {
      notebookLoadError = err;
    }
  }

  if (!saved || typeof saved !== 'object' ||
      (!saved.businessRaw && !saved.productsRaw && !saved.config && !saved.ui && typeof saved.isSample !== 'boolean')) {
    try {
      const localState = window.localStorage.getItem(APP_STATE_STORAGE_KEY);
      if (localState) saved = JSON.parse(localState);
    } catch (err) {
      const details = err && err.message ? err.message : String(err);
      setAppNotice(`No se pudieron recuperar los datos guardados en este navegador: ${details}`, true);
    }
  }

  if (saved && typeof saved === 'object') {
    if (saved.businessRaw) APP_STATE.businessRaw = saved.businessRaw;
    if (saved.productsRaw) APP_STATE.productsRaw = saved.productsRaw;
    if (saved.config && typeof saved.config === 'object') {
      APP_STATE.config = Object.assign({}, DEFAULT_CONFIG, saved.config);
    }
    if (saved.ui && typeof saved.ui === 'object') {
      APP_STATE.ui = Object.assign({}, DEFAULT_UI_STATE, saved.ui);
      if (!Array.isArray(APP_STATE.ui.completedActionIds)) APP_STATE.ui.completedActionIds = [];
    }
    if (typeof saved.isSample === 'boolean') APP_STATE.isSample = saved.isSample;
  }

  if (notebookLoadError && saved) {
    setAppNotice(`Se recuperaron los datos del navegador; no se pudo leer la sesión de Notebook: ${notebookLoadError.message || notebookLoadError}`);
  } else if (notebookLoadError && !saved) {
    setAppNotice(`No se pudo leer la sesión de Notebook: ${notebookLoadError.message || notebookLoadError}`, true);
  }

  const productsTableBody = document.getElementById('products-table-body');
  if (productsTableBody) {
    productsTableBody.addEventListener('click', evt => {
      const target = evt.target;
      const row = target && typeof target.closest === 'function' ? target.closest('tr[data-sku-id]') : null;
      if (row && productsTableBody.contains(row)) selectSkuForInspector(row.dataset.skuId);
    });
    productsTableBody.addEventListener('keydown', evt => {
      if (evt.key !== 'Enter' && evt.key !== ' ') return;
      const target = evt.target;
      const row = target && typeof target.closest === 'function' ? target.closest('tr[data-sku-id]') : null;
      if (row && productsTableBody.contains(row)) {
        evt.preventDefault();
        selectSkuForInspector(row.dataset.skuId);
      }
    });
  }

  const sortableHeaders = Array.from(document.querySelectorAll('.table-scroll thead th'));
  const sortKeys = ['title', 'logistics', 'price', 'impressions', 'visits', 'conversion', 'units', 'revenue', 'share', 'cohort'];
  sortableHeaders.forEach((header, index) => {
    header.setAttribute('tabindex', '0');
    header.setAttribute('role', 'button');
    header.setAttribute('aria-label', `Ordenar por ${header.textContent.trim()}`);
    const activateSort = () => sortProducts(sortKeys[index]);
    header.addEventListener('click', activateSort);
    header.addEventListener('keydown', evt => {
      if (evt.key === 'Enter' || evt.key === ' ') {
        evt.preventDefault();
        activateSort();
      }
    });
  });
  const initialSortIndex = sortKeys.indexOf(APP_STATE.ui.sortKey);
  if (initialSortIndex >= 0 && sortableHeaders[initialSortIndex]) {
    sortableHeaders[initialSortIndex].setAttribute(
      'aria-sort',
      APP_STATE.ui.sortDir === 'asc' ? 'ascending' : 'descending'
    );
  }

  syncControlsFromState();
  renderUploadStatus('business');
  renderUploadStatus('products');
  recomputeAndRenderAll();

  if (window.lucide && typeof window.lucide.createIcons === 'function') {
    window.lucide.createIcons();
  }
  if (window.notebookAppApi && typeof window.notebookAppApi.notifyAppReady === 'function') {
    window.notebookAppApi.notifyAppReady();
  }
}

document.addEventListener('DOMContentLoaded', initApp);
