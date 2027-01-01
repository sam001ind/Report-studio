import * as XLSX from 'xlsx';
import { isGuideSheet, readWorkbook } from './readWorkbook.js';
import JSZip from 'jszip';

export const DEFAULT_TEXT_HEADERS = [
  'CLIENTAPPTRANSCATIONREFERENCENUMBER',
  'TRANSCATIONREFERENCENUMBER',
  'DESCRIPTION',
  'OTHERPARAMETERS',
  'REF1'
];

export const EXCEL_MAX_CELL_CHARS = 32000;
export const DEFAULT_MAX_ROWS_PER_SHEET = 1000000;

const MAX_SHARED_STRINGS = 300000;
const MAX_INTERN_POOL = 100000;
const XML_BATCH_ROWS = 2000;
const SST_BATCH_ITEMS = 5000;
const CSV_SLICE_BYTES = 2 * 1024 * 1024;
const MAX_SCI_EXP = 30;

const XML_ENTITY_MAP = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'"
};

const yieldToMain = () => new Promise((resolve) => setTimeout(resolve, 0));

export const normalizeMergerKey = (key) =>
  String(key || '').toLowerCase().replace(/[^a-z0-9]/g, '');

export const isDesignatedTextHeader = (headerName, textHeaders = DEFAULT_TEXT_HEADERS) => {
  const norm = normalizeMergerKey(headerName);
  if (!norm) return false;
  return (textHeaders || []).some((th) => {
    const thNorm = normalizeMergerKey(th);
    if (!thNorm) return false;
    return norm === thNorm || norm.includes(thNorm) || thNorm.includes(norm);
  });
};

export const safeExcelCell = (val) => {
  if (val === null || val === undefined) return '';
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  // eslint-disable-next-line no-control-regex
  const cleaned = String(val).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
  if (cleaned.length > EXCEL_MAX_CELL_CHARS) {
    return `${cleaned.slice(0, EXCEL_MAX_CELL_CHARS - 16)}... [truncated]`;
  }
  return cleaned;
};

const decodeXmlEntities = (str) => {
  if (!str || str.indexOf('&') === -1) return str || '';
  return str.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, tok) => {
    if (tok[0] === '#') {
      const code = tok[1] === 'x' || tok[1] === 'X'
        ? parseInt(tok.slice(2), 16)
        : parseInt(tok.slice(1), 10);
      return Number.isFinite(code) && code >= 0 && code <= 0x10ffff
        ? String.fromCodePoint(code)
        : '';
    }
    return XML_ENTITY_MAP[tok] ?? '';
  });
};

export const escapeXml = (str) => {
  if (!str) return '';
  // eslint-disable-next-line no-control-regex
  return String(str).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '').replace(/[&<>"']/g, (ch) => {
    if (ch === '&') return '&amp;';
    if (ch === '<') return '&lt;';
    if (ch === '>') return '&gt;';
    if (ch === '"') return '&quot;';
    return '&apos;';
  });
};

const colLettersToIndex = (cellRef) => {
  if (!cellRef) return -1;
  let col = 0;
  for (let i = 0; i < cellRef.length; i++) {
    const ch = cellRef.charCodeAt(i);
    if (ch >= 65 && ch <= 90) {
      col = col * 26 + (ch - 64);
    } else if (ch >= 97 && ch <= 122) {
      col = col * 26 + (ch - 96);
    } else {
      break;
    }
  }
  return col - 1;
};

const COL_CACHE = [];
export const indexToColLetters = (colIdx) => {
  if (colIdx < COL_CACHE.length && COL_CACHE[colIdx] !== undefined) {
    return COL_CACHE[colIdx];
  }
  let n = colIdx + 1;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  if (colIdx < 512) COL_CACHE[colIdx] = s;
  return s;
};

const expandScientificString = (str) => {
  const parts = str.toLowerCase().split('e');
  if (parts.length !== 2) return str;
  const base = parts[0];
  const exp = parseInt(parts[1], 10);
  if (!Number.isFinite(exp) || exp <= 0 || exp > MAX_SCI_EXP) {
    return str;
  }
  const sign = base.startsWith('-') ? '-' : '';
  const unsigned = base.replace(/^[+-]/, '');
  const baseParts = unsigned.split('.');
  const intPart = baseParts[0];
  const fracPart = baseParts[1] || '';

  if (exp >= fracPart.length) {
    return `${sign}${intPart}${fracPart}${'0'.repeat(exp - fracPart.length)}`;
  }
  return `${sign}${intPart}${fracPart.slice(0, exp)}.${fracPart.slice(exp)}`;
};

export const formatMergerCellValue = (rawVal, { isNumericCell = false } = {}) => {
  if (rawVal === null || rawVal === undefined) return '';

  let val = rawVal;
  if (typeof rawVal === 'object') {
    if (rawVal.v !== undefined && rawVal.v !== null) {
      val = rawVal.v;
    } else if (rawVal.w !== undefined && rawVal.w !== null) {
      val = rawVal.w;
    } else {
      return '';
    }
  }

  let str;
  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return '';
    if (Number.isInteger(val)) {
      try {
        str = BigInt(Math.trunc(val)).toString();
      } catch {
        str = String(val);
      }
    } else {
      str = String(val);
    }
  } else {
    str = String(val).trim();
  }

  if (str === '') return '';
  const lower = str.toLowerCase();
  if (lower === 'null' || lower === 'undefined') return '';

  // Strictly expand scientific notation ONLY for numeric cells or explicit signed/decimal E-notation
  // so alphanumeric codes like "24E10002" or "2024E500000" are NEVER corrupted or blown up.
  const shouldExpandSci = isNumericCell
    ? /^[+-]?\d+(?:\.\d+)?[eE][+-]?\d{1,3}$/.test(str)
    : (/^[+-]?\d+(?:\.\d+)?[eE][+-]\d{1,2}$/.test(str) || /^[+-]?\d+\.\d+[eE]\d{1,2}$/.test(str));

  if (shouldExpandSci) {
    str = expandScientificString(str);
  }

  return safeExcelCell(str);
};

const extractXmlTextTags = (xmlFrag) => {
  if (!xmlFrag) return '';
  const cleaned = xmlFrag.indexOf('<rPh') !== -1
    ? xmlFrag.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '')
    : xmlFrag;
  let out = '';
  const re = /<t(?:\s[^>]*)?(?:\/>|>([\s\S]*?)<\/t>)/g;
  let m;
  while ((m = re.exec(cleaned)) !== null) {
    if (m[1] !== undefined) {
      out += decodeXmlEntities(m[1]);
    }
  }
  return out;
};

const streamReadSharedStrings = async (zipEntry) => {
  if (!zipEntry) return [];
  const sharedStrings = [];
  const dec = new TextDecoder('utf-8');
  let carry = '';

  const flushCarry = (isFinal = false) => {
    let searchFrom = 0;
    while (true) {
      const start = carry.indexOf('<si', searchFrom);
      if (start === -1) break;
      if (start + 3 >= carry.length) break;
      const nextChar = carry[start + 3];
      if (nextChar !== '>' && nextChar !== ' ' && nextChar !== '/' && nextChar !== '\t' && nextChar !== '\n' && nextChar !== '\r') {
        searchFrom = start + 3;
        continue;
      }
      const openEnd = carry.indexOf('>', start);
      if (openEnd === -1) break;
      if (carry[openEnd - 1] === '/') {
        sharedStrings.push('');
        searchFrom = openEnd + 1;
        continue;
      }
      const end = carry.indexOf('</si>', openEnd);
      if (end === -1) break;
      sharedStrings.push(extractXmlTextTags(carry.slice(openEnd + 1, end)));
      searchFrom = end + 5;
    }
    carry = isFinal ? '' : carry.slice(searchFrom);
  };

  await new Promise((resolve, reject) => {
    const stream = zipEntry.internalStream('uint8array');
    stream.on('data', (chunk) => {
      carry += dec.decode(chunk, { stream: true });
      flushCarry(false);
    });
    stream.on('end', () => {
      carry += dec.decode();
      flushCarry(true);
      resolve();
    });
    stream.on('error', reject);
    stream.resume();
  });

  return sharedStrings;
};

const resolveXlsxSheetTargets = async (zip) => {
  const wbEntry = zip.file('xl/workbook.xml');
  const relsEntry = zip.file('xl/_rels/workbook.xml.rels');

  if (wbEntry && relsEntry) {
    const [wbXml, relsXml] = await Promise.all([wbEntry.async('string'), relsEntry.async('string')]);
    const relMap = new Map();
    const relRe = /<Relationship\b([^>]*?)\/?>/g;
    let rm;
    while ((rm = relRe.exec(relsXml)) !== null) {
      const attrs = rm[1];
      const idM = /\bId="([^"]+)"/.exec(attrs);
      const tgtM = /\bTarget="([^"]+)"/.exec(attrs);
      if (idM && tgtM) {
        let target = tgtM[1].replace(/^\/+/, '');
        if (!target.startsWith('xl/')) target = `xl/${target}`;
        relMap.set(idM[1], target);
      }
    }

    const sheets = [];
    const sheetRe = /<sheet\b([^>]*?)\/?>/g;
    let sm;
    while ((sm = sheetRe.exec(wbXml)) !== null) {
      const attrs = sm[1];
      const nameM = /\bname="([^"]+)"/.exec(attrs);
      const ridM = /\br:id="([^"]+)"/.exec(attrs);
      if (nameM && ridM) {
        const path = relMap.get(ridM[1]);
        if (path && zip.file(path)) {
          sheets.push({ name: decodeXmlEntities(nameM[1]), path });
        }
      }
    }
    if (sheets.length > 0) return sheets;
  }

  return Object.keys(zip.files)
    .filter((p) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(p))
    .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
    .map((path, idx) => ({ name: `Sheet${idx + 1}`, path }));
};

const parseXmlRowCells = (rowInnerXml, sharedStrings) => {
  const cells = [];
  const numericFlags = [];
  let hasData = false;
  let autoCol = 0;

  const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  let m;
  while ((m = cellRe.exec(rowInnerXml)) !== null) {
    const attrs = m[1] || '';
    const inner = m[2] || '';
    const refMatch = /\br="([A-Za-z]+\d+)"/.exec(attrs);
    const colIdx = refMatch ? colLettersToIndex(refMatch[1]) : autoCol;
    autoCol = colIdx + 1;
    if (colIdx < 0) continue;

    let val = '';
    let isNumericCell = false;

    if (inner) {
      const typeMatch = /\bt="([^"]+)"/.exec(attrs);
      const cellType = typeMatch ? typeMatch[1] : '';

      if (cellType === 'inlineStr') {
        val = extractXmlTextTags(inner);
      } else if (cellType === 's') {
        const vMatch = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(inner);
        if (vMatch) {
          const sIdx = parseInt(vMatch[1].trim(), 10);
          val = Number.isFinite(sIdx) && sharedStrings[sIdx] !== undefined ? sharedStrings[sIdx] : '';
        }
      } else if (cellType === 'b') {
        const vMatch = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(inner);
        if (vMatch) {
          const rawB = vMatch[1].trim();
          val = rawB === '1' ? 'TRUE' : rawB === '0' ? 'FALSE' : rawB;
        }
      } else if (cellType === 'str' || cellType === 'e') {
        const vMatch = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(inner);
        if (vMatch) {
          val = decodeXmlEntities(vMatch[1]);
        }
      } else {
        // Empty type or t="n" -> numeric cell
        isNumericCell = true;
        const vMatch = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(inner);
        if (vMatch) {
          val = decodeXmlEntities(vMatch[1]);
        } else if (inner.indexOf('<t') !== -1) {
          isNumericCell = false;
          val = extractXmlTextTags(inner);
        }
      }
    }

    if (val !== '' && String(val).trim() !== '') {
      hasData = true;
    }
    cells[colIdx] = val;
    numericFlags[colIdx] = isNumericCell;
  }

  return { cells, numericFlags, hasData };
};

/** Sheet names of an .xlsx/.xlsm file, in workbook order, without reading the rows. */
export const listXlsxSheetNames = async (buffer) => {
  const zip = await JSZip.loadAsync(buffer);
  return (await resolveXlsxSheetTargets(zip)).map((s) => s.name);
};

// sheetNames: optional list; when given, only those sheets are read
export const streamReadXlsxRows = async (
  buffer,
  { headerRow = 1, sheetNames = null, onSheetHeader, onRow, onProgress = null } = {}
) => {
  const zip = await JSZip.loadAsync(buffer);
  const all = await resolveXlsxSheetTargets(zip);
  const sheets = all.filter((s) =>
    sheetNames ? sheetNames.includes(s.name) : all.length === 1 || !isGuideSheet(s.name)
  );
  if (sheets.length === 0) return { sheetsProcessed: 0 };

  const sharedStrings = await streamReadSharedStrings(zip.file('xl/sharedStrings.xml'));
  let sheetsProcessed = 0;

  for (const sheet of sheets) {
    const zipEntry = zip.file(sheet.path);
    if (!zipEntry) continue;

    if (onProgress) onProgress(`Reading sheet "${sheet.name}"...`);

    const dec = new TextDecoder('utf-8');
    let carry = '';
    let lastRowNum = 0;
    let headerFound = false;

    const handleRowXml = (attrs, innerXml) => {
      const rMatch = /\br="(\d+)"/.exec(attrs);
      const rowNum = rMatch ? parseInt(rMatch[1], 10) : lastRowNum + 1;
      lastRowNum = rowNum;
      if (rowNum < headerRow || !innerXml) return;

      const { cells, numericFlags, hasData } = parseXmlRowCells(innerXml, sharedStrings);
      if (!hasData) return;

      if (!headerFound) {
        headerFound = true;
        if (onSheetHeader) onSheetHeader(cells, sheet.name);
        return;
      }
      if (onRow) onRow(cells, numericFlags, sheet.name);
    };

    const flushCarry = (isFinal = false) => {
      let pos = 0;
      while (true) {
        const rowStart = carry.indexOf('<row', pos);
        if (rowStart === -1) break;
        if (rowStart + 4 >= carry.length) break;
        const nextChar = carry[rowStart + 4];
        if (nextChar !== '>' && nextChar !== ' ' && nextChar !== '/' && nextChar !== '\t' && nextChar !== '\n' && nextChar !== '\r') {
          pos = rowStart + 4;
          continue;
        }
        const openEnd = carry.indexOf('>', rowStart);
        if (openEnd === -1) break;
        const attrs = carry.slice(rowStart + 4, openEnd);
        if (carry[openEnd - 1] === '/') {
          handleRowXml(attrs, '');
          pos = openEnd + 1;
          continue;
        }
        const rowEnd = carry.indexOf('</row>', openEnd);
        if (rowEnd === -1) break;
        handleRowXml(attrs, carry.slice(openEnd + 1, rowEnd));
        pos = rowEnd + 6;
      }
      if (pos > 0) {
        carry = carry.slice(pos);
      } else if (!isFinal && carry.length > 262144 && carry.indexOf('<row') === -1) {
        carry = carry.slice(-1024);
      }
    };

    await new Promise((resolve, reject) => {
      const stream = zipEntry.internalStream('uint8array');
      stream.on('data', (chunk) => {
        carry += dec.decode(chunk, { stream: true });
        flushCarry(false);
      });
      stream.on('end', () => {
        carry += dec.decode();
        flushCarry(true);
        resolve();
      });
      stream.on('error', reject);
      stream.resume();
    });

    sheetsProcessed += 1;
    await yieldToMain();
  }

  return { sheetsProcessed };
};

export const streamReadCsvRows = async (
  buffer,
  { headerRow = 1, onSheetHeader, onRow } = {}
) => {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const dec = new TextDecoder('utf-8');

  let rowNum = 0;
  let headerFound = false;
  let currentRow = [];
  let currentField = '';
  let inQuotes = false;
  let pendingQuote = false;
  let skipNextLf = false;

  const emitRow = () => {
    currentRow.push(currentField);
    currentField = '';
    rowNum += 1;
    const row = currentRow;
    currentRow = [];

    if (rowNum < headerRow) return;
    let hasData = false;
    for (let i = 0; i < row.length; i++) {
      if (row[i] && row[i].trim() !== '') {
        hasData = true;
        break;
      }
    }
    if (!hasData) return;

    if (!headerFound) {
      headerFound = true;
      if (onSheetHeader) onSheetHeader(row, 'CSV');
      return;
    }
    if (onRow) onRow(row, [], 'CSV');
  };

  for (let offset = 0; offset < bytes.byteLength; offset += CSV_SLICE_BYTES) {
    const end = Math.min(offset + CSV_SLICE_BYTES, bytes.byteLength);
    let text = dec.decode(bytes.subarray(offset, end), { stream: end < bytes.byteLength });
    if (offset === 0 && text.charCodeAt(0) === 0xfeff) {
      text = text.slice(1);
    }

    for (let i = 0; i < text.length; i++) {
      const ch = text[i];

      if (skipNextLf) {
        skipNextLf = false;
        if (ch === '\n') continue;
      }

      if (pendingQuote) {
        pendingQuote = false;
        if (ch === '"') {
          currentField += '"';
          continue;
        }
        inQuotes = false;
      }

      if (inQuotes) {
        if (ch === '"') {
          pendingQuote = true;
        } else {
          currentField += ch;
        }
        continue;
      }

      if (ch === '"' && currentField === '') {
        inQuotes = true;
      } else if (ch === ',') {
        currentRow.push(currentField);
        currentField = '';
      } else if (ch === '\r') {
        skipNextLf = true;
        emitRow();
      } else if (ch === '\n') {
        emitRow();
      } else {
        currentField += ch;
      }
    }

    if (end < bytes.byteLength) await yieldToMain();
  }

  const tail = dec.decode();
  if (tail) {
    currentField += tail;
  }
  if (currentField !== '' || currentRow.length > 0) {
    emitRow();
  }

  return { sheetsProcessed: 1 };
};

export const readLegacyXlsRows = (
  buffer,
  { headerRow = 1, sheetNames = null, onSheetHeader, onRow } = {}
) => {
  const workbook = readWorkbook(buffer, {
    type: 'array',
    cellDates: false,
    cellText: true,
    cellNF: true,
    dense: true,
    raw: true
  });

  let sheetsProcessed = 0;
  for (const sheetName of workbook.SheetNames) {
    if (sheetNames && !sheetNames.includes(sheetName)) continue;
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;

    let maxRow = -1;
    let maxCol = -1;
    for (const key of Object.keys(sheet)) {
      if (key[0] === '!') continue;
      if (!isNaN(key)) {
        const rIdx = parseInt(key, 10);
        const row = sheet[rIdx];
        if (Array.isArray(row) && row.length > 0) {
          if (rIdx > maxRow) maxRow = rIdx;
          if (row.length - 1 > maxCol) maxCol = row.length - 1;
        }
      }
    }
    if (maxRow === -1 && sheet['!ref']) {
      try {
        const decoded = XLSX.utils.decode_range(sheet['!ref']);
        maxRow = decoded.e.r;
        maxCol = decoded.e.c;
      } catch {
        continue;
      }
    }
    if (maxRow === -1 || maxCol < 0) continue;

    let headerFound = false;
    for (let r = Math.max(0, headerRow - 1); r <= maxRow; r++) {
      const denseRow = Array.isArray(sheet[r]) ? sheet[r] : null;
      const cells = [];
      const numericFlags = [];
      let hasData = false;

      for (let c = 0; c <= maxCol; c++) {
        const cell = denseRow ? denseRow[c] : sheet[XLSX.utils.encode_cell({ r, c })];
        if (!cell) continue;
        const val = cell.v !== undefined && cell.v !== null ? cell.v : cell.w;
        if (val !== undefined && val !== null && String(val).trim() !== '') {
          hasData = true;
        }
        cells[c] = val !== undefined && val !== null ? val : '';
        numericFlags[c] = cell.t === 'n';
      }

      if (!hasData) continue;

      if (!headerFound) {
        headerFound = true;
        if (onSheetHeader) onSheetHeader(cells, sheetName);
      } else if (onRow) {
        onRow(cells, numericFlags, sheetName);
      }
    }
    sheetsProcessed += 1;
  }

  return { sheetsProcessed };
};

export const mergeSpreadsheetFiles = async (
  files = [],
  { headerRow = 1, includeSourceFile = true, onProgress = null } = {}
) => {
  const safeHeaderRow = Math.max(1, Number.parseInt(headerRow, 10) || 1);
  const masterHeaders = [];
  const masterHeaderNormMap = Object.create(null);

  if (includeSourceFile) {
    masterHeaders.push('Source File');
    masterHeaderNormMap.sourcefile = 0;
  }

  const internPool = new Map();
  const intern = (str) => {
    if (!str) return '';
    if (str.length > 64) return str;
    const hit = internPool.get(str);
    if (hit !== undefined) return hit;
    if (internPool.size < MAX_INTERN_POOL) {
      internPool.set(str, str);
    }
    return str;
  };

  const rows = [];

  for (let fIdx = 0; fIdx < files.length; fIdx++) {
    const fileEntry = files[fIdx];
    const fileName = fileEntry?.name || `file_${fIdx + 1}`;
    const ext = fileName.split('.').pop().toLowerCase();
    const internedFileName = includeSourceFile ? intern(safeExcelCell(fileName)) : '';

    if (onProgress) {
      onProgress(`Reading file ${fIdx + 1}/${files.length}: ${fileName}...`);
      await yieldToMain();
    }

    const buffer = fileEntry.buffer
      ? fileEntry.buffer
      : await fileEntry.file.arrayBuffer();

    let currentSheetHeaderMap = [];

    const handleSheetHeader = (headerCells) => {
      currentSheetHeaderMap = [];
      const sheetNormCounts = Object.create(null);
      for (let c = 0; c < headerCells.length; c++) {
        const rawH = headerCells[c];
        const hName = safeExcelCell(rawH !== undefined && rawH !== null ? String(rawH).trim() : '');
        if (!hName) continue;
        const norm = normalizeMergerKey(hName);
        if (!norm) continue;
        const occ = (sheetNormCounts[norm] || 0) + 1;
        sheetNormCounts[norm] = occ;
        const mapKey = occ === 1 ? norm : `${norm}__dup${occ}`;
        if (masterHeaderNormMap[mapKey] === undefined) {
          const newIdx = masterHeaders.length;
          masterHeaders.push(hName);
          masterHeaderNormMap[mapKey] = newIdx;
          currentSheetHeaderMap[c] = newIdx;
        } else {
          currentSheetHeaderMap[c] = masterHeaderNormMap[mapKey];
        }
      }
    };

    const handleRow = (cells, numericFlags) => {
      const rowArr = [];
      if (includeSourceFile) {
        rowArr[0] = internedFileName;
      }
      for (let c = 0; c < currentSheetHeaderMap.length; c++) {
        const masterIdx = currentSheetHeaderMap[c];
        if (masterIdx === undefined) continue;
        const formatted = formatMergerCellValue(cells[c], {
          isNumericCell: Boolean(numericFlags?.[c])
        });
        if (formatted !== '') {
          rowArr[masterIdx] = intern(formatted);
        }
      }
      rows.push(rowArr);
    };

    if (ext === 'csv') {
      await streamReadCsvRows(buffer, {
        headerRow: safeHeaderRow,
        onSheetHeader: handleSheetHeader,
        onRow: handleRow
      });
    } else if (ext === 'xlsx' || ext === 'xlsm') {
      try {
        await streamReadXlsxRows(buffer, {
          headerRow: safeHeaderRow,
          onSheetHeader: handleSheetHeader,
          onRow: handleRow,
          onProgress
        });
      } catch (streamErr) {
        console.warn(`Streaming OOXML read failed for ${fileName}, falling back to SheetJS:`, streamErr);
        readLegacyXlsRows(buffer, {
          headerRow: safeHeaderRow,
          onSheetHeader: handleSheetHeader,
          onRow: handleRow
        });
      }
    } else {
      readLegacyXlsRows(buffer, {
        headerRow: safeHeaderRow,
        onSheetHeader: handleSheetHeader,
        onRow: handleRow
      });
    }

    if (onProgress) {
      onProgress(`Loaded ${rows.length.toLocaleString()} merged row(s) (${fIdx + 1}/${files.length} files)...`);
      await yieldToMain();
    }
  }

  if (masterHeaders.length === 0 || rows.length === 0) {
    throw new Error('No sheets contained data at the selected header row.');
  }

  return {
    masterHeaders,
    rows,
    totalRows: rows.length,
    fileCount: files.length
  };
};

const canUseBrowserBlob = () =>
  typeof Blob !== 'undefined' && typeof FileReader !== 'undefined';

const concatUint8Arrays = (chunks) => {
  let totalLen = 0;
  for (let i = 0; i < chunks.length; i++) {
    totalLen += chunks[i].byteLength;
  }
  const merged = new Uint8Array(totalLen);
  let offset = 0;
  for (let i = 0; i < chunks.length; i++) {
    merged.set(chunks[i], offset);
    offset += chunks[i].byteLength;
  }
  return merged;
};

const packByteChunks = (chunks, outputType = 'auto') => {
  const wantBlob = outputType === 'blob' || (outputType === 'auto' && canUseBrowserBlob());
  if (wantBlob && canUseBrowserBlob()) {
    return new Blob(chunks);
  }
  return concatUint8Arrays(chunks);
};

const needsXmlSpacePreserve = (str) =>
  str.length > 0 && (str[0] === ' ' || str[str.length - 1] === ' ' || str.includes('\n') || str.includes('\r') || str.includes('\t'));

const buildStylesXml = () =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<fonts count="2">' +
  '<font><sz val="11"/><name val="Calibri"/></font>' +
  '<font><b/><sz val="11"/><name val="Calibri"/></font>' +
  '</fonts>' +
  '<fills count="2">' +
  '<fill><patternFill patternType="none"/></fill>' +
  '<fill><patternFill patternType="gray125"/></fill>' +
  '</fills>' +
  '<borders count="1">' +
  '<border><left/><right/><top/><bottom/><diagonal/></border>' +
  '</borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="3">' +
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
  '<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
  '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
  '</cellXfs>' +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
  '</styleSheet>';

const buildContentTypesXml = (sheetCount) => {
  const sheetOverrides = [];
  for (let s = 1; s <= sheetCount; s++) {
    sheetOverrides.push(
      `<Override PartName="/xl/worksheets/sheet${s}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    );
  }
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
    sheetOverrides.join('') +
    '</Types>'
  );
};

const buildRootRelsXml = () =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
  '</Relationships>';

const buildWorkbookXml = (sheetNames) => {
  const sheetsXml = sheetNames
    .map((name, i) => `<sheet name="${escapeXml(name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
    .join('');
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<sheets>${sheetsXml}</sheets>` +
    '</workbook>'
  );
};

const buildWorkbookRelsXml = (sheetCount) => {
  const rels = [];
  for (let s = 1; s <= sheetCount; s++) {
    rels.push(
      `<Relationship Id="rId${s}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${s}.xml"/>`
    );
  }
  rels.push(
    `<Relationship Id="rId${sheetCount + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`
  );
  rels.push(
    `<Relationship Id="rId${sheetCount + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>`
  );
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    rels.join('') +
    '</Relationships>'
  );
};

export const buildMergedXlsx = async (
  masterHeaders = [],
  rows = [],
  {
    textHeaders = DEFAULT_TEXT_HEADERS,
    autoDetectLongNumbers = true,
    maxRowsPerSheet = DEFAULT_MAX_ROWS_PER_SHEET,
    outputType = 'auto',
    onProgress = null
  } = {}
) => {
  const enc = new TextEncoder();
  const safeSheetCap = Math.max(1, Math.min(Number(maxRowsPerSheet) || DEFAULT_MAX_ROWS_PER_SHEET, 1048575));
  const totalRows = rows.length;
  const colCount = masterHeaders.length;
  const sheetCount = Math.max(1, Math.ceil(totalRows / safeSheetCap));
  const sheetNames = [];
  for (let s = 1; s <= sheetCount; s++) {
    sheetNames.push(s === 1 ? 'Merged' : `Merged_${s}`);
  }

  const textColSet = new Set();
  for (let c = 0; c < colCount; c++) {
    if (isDesignatedTextHeader(masterHeaders[c], textHeaders)) {
      textColSet.add(c);
    }
  }

  // Hybrid Shared Strings Table (capped to keep RAM bounded even with millions of unique IDs)
  const sstMap = new Map();
  const sstList = [];
  let sstRefCount = 0;

  const formatStringCellXml = (ref, str, styleAttr) => {
    const existing = sstMap.get(str);
    if (existing !== undefined) {
      sstRefCount += 1;
      return `<c r="${ref}"${styleAttr} t="s"><v>${existing}</v></c>`;
    }
    if (sstList.length < MAX_SHARED_STRINGS) {
      const idx = sstList.length;
      sstList.push(str);
      sstMap.set(str, idx);
      sstRefCount += 1;
      return `<c r="${ref}"${styleAttr} t="s"><v>${idx}</v></c>`;
    }
    const spaceAttr = needsXmlSpacePreserve(str) ? ' xml:space="preserve"' : '';
    return `<c r="${ref}"${styleAttr} t="inlineStr"><is><t${spaceAttr}>${escapeXml(str)}</t></is></c>`;
  };

  const colLetters = [];
  for (let c = 0; c < colCount; c++) {
    colLetters.push(indexToColLetters(c));
  }
  const lastColLetter = colCount > 0 ? colLetters[colCount - 1] : 'A';

  const zip = new JSZip();

  for (let sIdx = 0; sIdx < sheetCount; sIdx++) {
    const startRow = sIdx * safeSheetCap;
    const endRow = Math.min(startRow + safeSheetCap, totalRows);
    const dataRowCount = endRow - startRow;
    const lastExcelRow = dataRowCount + 1;

    // Auto column widths from header + first 200 rows of this sheet
    const colWidths = [];
    for (let c = 0; c < colCount; c++) {
      let maxLen = String(masterHeaders[c] || '').length;
      const sampleEnd = Math.min(startRow + 200, endRow);
      for (let r = startRow; r < sampleEnd; r++) {
        const val = rows[r]?.[c];
        if (val && val.length > maxLen) {
          maxLen = val.length;
        }
      }
      colWidths.push(Math.min(Math.max(maxLen + 3, 14), 50));
    }

    const colsXml =
      '<cols>' +
      colWidths
        .map((w, c) => `<col min="${c + 1}" max="${c + 1}" width="${w}" customWidth="1"/>`)
        .join('') +
      '</cols>';

    const sheetChunks = [];
    sheetChunks.push(
      enc.encode(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        `<dimension ref="A1:${lastColLetter}${lastExcelRow}"/>` +
        '<sheetViews><sheetView workbookViewId="0"/></sheetViews>' +
        '<sheetFormatPr defaultRowHeight="15"/>' +
        colsXml +
        '<sheetData>'
      )
    );

    // Header row (Row 1, Bold style s="2")
    const headerCellsXml = [];
    for (let c = 0; c < colCount; c++) {
      headerCellsXml.push(formatStringCellXml(`${colLetters[c]}1`, safeExcelCell(masterHeaders[c]), ' s="2"'));
    }
    sheetChunks.push(enc.encode(`<row r="1">${headerCellsXml.join('')}</row>`));

    // Data rows emitted in bounded chunks so no JS string ever approaches V8 limit
    let batchParts = [];
    for (let r = startRow; r < endRow; r++) {
      const excelRowNum = r - startRow + 2;
      const rowData = rows[r];
      const cellParts = [];

      if (rowData) {
        for (let c = 0; c < colCount; c++) {
          const val = rowData[c];
          if (val === undefined || val === null || val === '') continue;
          const ref = `${colLetters[c]}${excelRowNum}`;

          const isTextCol = textColSet.has(c);
          const isLongNumber = autoDetectLongNumbers && /^\d{12,}$/.test(val);
          const hasLeadingZero = val.length > 1 && /^0\d+$/.test(val);

          if (isTextCol || isLongNumber || hasLeadingZero) {
            cellParts.push(formatStringCellXml(ref, val, ' s="1"'));
          } else if (/^-?(?:0|[1-9]\d{0,10})(?:\.\d+)?$/.test(val) && Number.isFinite(Number(val))) {
            cellParts.push(`<c r="${ref}"><v>${val}</v></c>`);
          } else {
            cellParts.push(formatStringCellXml(ref, val, ''));
          }
        }
      }

      batchParts.push(`<row r="${excelRowNum}">${cellParts.join('')}</row>`);

      if (batchParts.length >= XML_BATCH_ROWS) {
        sheetChunks.push(enc.encode(batchParts.join('')));
        batchParts = [];
        if (onProgress) {
          onProgress(
            `Writing sheet ${sIdx + 1}/${sheetCount}: ${(r - startRow + 1).toLocaleString()} / ${dataRowCount.toLocaleString()} rows...`
          );
          await yieldToMain();
        }
      }
    }

    if (batchParts.length > 0) {
      sheetChunks.push(enc.encode(batchParts.join('')));
    }

    sheetChunks.push(
      enc.encode(
        '</sheetData>' +
        `<autoFilter ref="A1:${lastColLetter}${lastExcelRow}"/>` +
        '</worksheet>'
      )
    );

    zip.file(`xl/worksheets/sheet${sIdx + 1}.xml`, packByteChunks(sheetChunks, outputType));
  }

  // Build xl/sharedStrings.xml in chunks
  const sstChunks = [];
  sstChunks.push(
    enc.encode(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sstRefCount}" uniqueCount="${sstList.length}">`
    )
  );
  let sstParts = [];
  for (let i = 0; i < sstList.length; i++) {
    const s = sstList[i];
    const spaceAttr = needsXmlSpacePreserve(s) ? ' xml:space="preserve"' : '';
    sstParts.push(`<si><t${spaceAttr}>${escapeXml(s)}</t></si>`);
    if (sstParts.length >= SST_BATCH_ITEMS) {
      sstChunks.push(enc.encode(sstParts.join('')));
      sstParts = [];
    }
  }
  if (sstParts.length > 0) {
    sstChunks.push(enc.encode(sstParts.join('')));
  }
  sstChunks.push(enc.encode('</sst>'));

  zip.file('xl/sharedStrings.xml', packByteChunks(sstChunks, outputType));
  zip.file('xl/styles.xml', buildStylesXml());
  zip.file('xl/workbook.xml', buildWorkbookXml(sheetNames));
  zip.file('xl/_rels/workbook.xml.rels', buildWorkbookRelsXml(sheetCount));
  zip.file('_rels/.rels', buildRootRelsXml());
  zip.file('[Content_Types].xml', buildContentTypesXml(sheetCount));

  if (onProgress) {
    onProgress('Compressing merged Excel workbook...');
    await yieldToMain();
  }

  const resolvedZipType =
    outputType === 'blob' || (outputType === 'auto' && canUseBrowserBlob())
      ? 'blob'
      : 'uint8array';

  const data = await zip.generateAsync({
    type: resolvedZipType,
    compression: 'DEFLATE',
    compressionOptions: { level: 3 }
  });

  return { data, sheetCount, totalRows };
};

const escapeCsvField = (val) => {
  if (val === undefined || val === null || val === '') return '';
  const s = String(val);
  if (s.includes(',') || s.includes('"') || s.includes('\n') || s.includes('\r')) {
    return `"${s.replace(/"/g, '""')}"`;
  }
  return s;
};

export const buildMergedCsv = async (
  masterHeaders = [],
  rows = [],
  { outputType = 'auto', onProgress = null } = {}
) => {
  const enc = new TextEncoder();
  const colCount = masterHeaders.length;
  const chunks = [];

  chunks.push(enc.encode('\uFEFF' + masterHeaders.map(escapeCsvField).join(',') + '\r\n'));

  let batchLines = [];
  for (let r = 0; r < rows.length; r++) {
    const rowData = rows[r];
    const lineParts = new Array(colCount);
    for (let c = 0; c < colCount; c++) {
      lineParts[c] = escapeCsvField(rowData?.[c]);
    }
    batchLines.push(lineParts.join(','));

    if (batchLines.length >= XML_BATCH_ROWS) {
      chunks.push(enc.encode(batchLines.join('\r\n') + '\r\n'));
      batchLines = [];
      if (onProgress) {
        onProgress(`Generating CSV: ${(r + 1).toLocaleString()} / ${rows.length.toLocaleString()} rows...`);
        await yieldToMain();
      }
    }
  }

  if (batchLines.length > 0) {
    chunks.push(enc.encode(batchLines.join('\r\n') + '\r\n'));
  }

  const data = packByteChunks(chunks, outputType);
  return { data, totalRows: rows.length };
};
