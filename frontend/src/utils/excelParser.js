import * as XLSX from "xlsx";
import { readWorkbook } from './readWorkbook.js';
import JSZip from "jszip";
import { sanitizeSpreadsheetRows, validateUploadedFile } from "./securityGuard.js";

const ALLOWED_UPLOAD_EXTENSIONS = [
  ".xlsx", ".xls", ".csv", ".xlsm", ".tsv", ".txt", ".html", ".htm", ".xml", ".xlsb", ".ods", ".zip"
];
const MAX_UPLOAD_BYTES = 100 * 1024 * 1024;

const assertSafeUploadInput = (file) => {
  if (!file) return;
  if (typeof file.size === "number" && file.size > MAX_UPLOAD_BYTES) {
    throw new Error("Uploaded file exceeds the 100 MB safety limit.");
  }
  if (typeof file.name === "string" && file.name.trim() !== "") {
    const check = validateUploadedFile(file, {
      allowedExtensions: ALLOWED_UPLOAD_EXTENSIONS,
      maxBytes: MAX_UPLOAD_BYTES
    });
    if (!check.valid) {
      throw new Error(check.error);
    }
  }
};

/**
 * Checks if a zip entry path is a macOS/System artifact or directory
 */
const isIgnoredZipEntry = (name, zipEntry) => {
  if (!name || (zipEntry && zipEntry.dir)) return true;
  if (name.includes("__MACOSX") || name.includes(".DS_Store")) return true;
  const basename = name.split("/").pop();
  if (basename.startsWith("._") || basename.startsWith(".")) return true;
  return false;
};

/**
 * Checks if a file name matches known spreadsheet/data file extensions
 */
const hasSpreadsheetExtension = (name) => {
  return /\.(xlsx|xls|csv|xlsm|tsv|txt|html|htm|xml|xlsb|ods)$/i.test(name);
};

/**
 * Safely determines if an uploaded File or Blob represents a ZIP archive.
 */
const isZipFileInput = (file) => {
  if (!file) return false;
  const name = String(file.name || "").toLowerCase();
  const type = String(file.type || "").toLowerCase();
  return name.endsWith(".zip") || type === "application/zip" || type === "application/x-zip-compressed";
};

/**
 * Loads a ZIP archive reliably from either a File/Blob or binary buffer.
 */
const loadZipArchive = async (file) => {
  const input = typeof file?.arrayBuffer === "function" ? await file.arrayBuffer() : file;
  return JSZip.loadAsync(input);
};

/**
 * Strips 1899 / 1900 date and GMT timezone artifacts from time strings.
 * Excel stores time-only values with base epoch Dec 30, 1899, which SheetJS
 * converts to e.g. "Sat Dec 30 1899 13:30:00 GMT+0521 (India Standard Time)".
 * This function preserves clean time text (e.g. "13:30", "13:30:00", "13:30 - 15:00", "01:30 PM").
 */
export const cleanTimeText = (val) => {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) {
    if (val.getFullYear() <= 1900) {
      const hh = String(val.getHours()).padStart(2, '0');
      const mm = String(val.getMinutes()).padStart(2, '0');
      const ss = val.getSeconds() ? ':' + String(val.getSeconds()).padStart(2, '0') : '';
      return `${hh}:${mm}${ss}`;
    }
    return val.toLocaleTimeString();
  }
  // Excel keeps a time as a part of a day: 0.5625 is 01:30 PM
  if ((typeof val === 'number' || /^0?\.\d{2,}$/.test(String(val).trim())) && Number(val) > 0 && Number(val) < 1) {
    const minutes = Math.round(Number(val) * 1440) % 1440;
    const hours = Math.floor(minutes / 60);
    return `${String(hours % 12 || 12).padStart(2, '0')}:${String(minutes % 60).padStart(2, '0')} ${hours >= 12 ? 'PM' : 'AM'}`;
  }
  let str = String(val).trim();
  // Match full JS date strings for 1899 / 1900 (e.g. "Sat Dec 30 1899 13:30:00 GMT+0521 (India Standard Time)")
  const regex = /(?:[A-Za-z]{3}\s+[A-Za-z]{3}\s+\d+\s+)?(?:1899|1900)\s+(\d{1,2}:\d{2}(?::\d{2})?)\s+GMT[^\s-]+(?:\s*\([^)]*\))?/gi;
  str = str.replace(regex, '$1');
  // Match ISO strings for 1899 / 1900
  str = str.replace(/(?:1899|1900)-12-30[T\s](\d{1,2}:\d{2}(?::\d{2})?)(?:\.\d+)?Z?/gi, '$1');
  return str.trim();
};

/**
 * Normalizes text for comparison / composite deduplication keys:
 * Strips non-breaking spaces, zero-width characters, leading/trailing dots and spaces,
 * collapses internal whitespace sequences, and converts to lowercase.
 */
export const normalizeKeyText = (str) => {
  if (str === null || str === undefined) return '';
  return String(str)
    .replace(/[\u00A0\u200B\uFEFF]/g, ' ')
    .trim()
    .replace(/^[\s.]+|[\s.]+$/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
};

/**
 * Cleans user-facing text:
 * Strips non-breaking spaces, zero-width characters, and leading/trailing dots and whitespace,
 * while preserving original letter casing and internal structure.
 */
export const cleanDisplayField = (str) => {
  if (str === null || str === undefined) return '';
  return String(str)
    .replace(/[\u00A0\u200B\uFEFF]/g, ' ')
    .trim()
    .replace(/^[\s.]+|[\s.]+$/g, '')
    .trim();
};

/**
 * Sanitizes worksheet cells: if a cell is an Excel time-only value (epoch year <= 1900),
 * replace it with the formatted text string (cell.w) or clean time string, keeping it as text.
 */
export const sanitizeWorksheetTimes = (sheet) => {
  if (!sheet || typeof sheet !== 'object') return sheet;

  const fixCell = (cell) => {
    if (!cell || typeof cell !== 'object') return;
    if (cell.t === 'd' || cell.v instanceof Date) {
      const d = cell.v;
      if (d instanceof Date && d.getFullYear() <= 1900) {
        let timeStr = cell.w;
        if (!timeStr) {
          const hh = String(d.getHours()).padStart(2, '0');
          const mm = String(d.getMinutes()).padStart(2, '0');
          const ss = d.getSeconds() ? ':' + String(d.getSeconds()).padStart(2, '0') : '';
          timeStr = `${hh}:${mm}${ss}`;
        }
        cell.t = 's';
        cell.v = timeStr;
        cell.w = timeStr;
      }
    }
  };

  for (const key of Object.keys(sheet)) {
    if (key.startsWith('!')) continue;
    const val = sheet[key];
    if (Array.isArray(val)) {
      for (let c = 0; c < val.length; c++) fixCell(val[c]);
    } else {
      fixCell(val);
    }
  }
  return sheet;
};

/**
 * Parses Excel files, and CSV, TSV or HTML tables saved as .xls/.xlsx, in the memory-efficient dense mode.
 */
export const parseWorkbookFromBuffer = (buffer) => {
  let wb = null;
  try {
    wb = readWorkbook(buffer, { cellDates: false, dense: true });
  } catch {
    return null;
  }

  if (wb && wb.Sheets) {
    Object.keys(wb.Sheets).forEach(sheetName => {
      sanitizeWorksheetTimes(wb.Sheets[sheetName]);
    });
  }
  return wb;
};

/** Rows as objects. Title lines above the headings (one or two filled cells over a wide table) are skipped. */
const sheetToRows = (sheet) => {
  if (!sheet["!ref"]) return [];
  const area = XLSX.utils.decode_range(sheet["!ref"]);
  const top = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    defval: "",
    blankrows: true,
    range: { s: area.s, e: { r: Math.min(area.e.r, area.s.r + 14), c: area.e.c } }
  });
  const filled = top.map((row) => row.filter((c) => String(c ?? "").trim() !== "").length);
  const widest = Math.max(0, ...filled);
  const skip = filled[0] <= 2 && widest >= 4 ? filled.findIndex((n) => n >= widest * 0.6) : 0;
  return XLSX.utils.sheet_to_json(sheet, { defval: "", range: area.s.r + skip });
};

/**
 * Universal Streamlined Spreadsheet & ZIP Archive Reader (Returns JSON Objects)
 * Auto-extracts any spreadsheets from ZIPs (including nested folders & HTML/ERP exports).
 */
export const readSpreadsheetFile = async (file) => {
  assertSafeUploadInput(file);
  let allRows = [];
  let detectedCols = [];

  const isZip = isZipFileInput(file);

  if (isZip) {
    try {
      const zip = await loadZipArchive(file);
      const allEntries = Object.keys(zip.files).filter(name => !isIgnoredZipEntry(name, zip.files[name]));

      // 1. Try files with spreadsheet extensions first
      let targetFiles = allEntries.filter(hasSpreadsheetExtension);

      // 2. If no extensions match, try ALL non-system files in the ZIP
      if (targetFiles.length === 0) {
        targetFiles = allEntries;
      }

      for (const name of targetFiles) {
        try {
          const uint8 = await zip.files[name].async("uint8array");
          const wb = parseWorkbookFromBuffer(uint8);

          if (wb && wb.SheetNames && wb.SheetNames.length > 0) {
            wb.SheetNames.forEach(sheetName => {
              const sheet = wb.Sheets[sheetName];
              if (sheet) {
                const json = sheetToRows(sheet);
                if (json && json.length > 0) {
                  if (detectedCols.length === 0) {
                    detectedCols = Object.keys(json[0]);
                  }
                  allRows = allRows.concat(json);
                }
              }
            });
          }
        } catch (fileErr) {
          console.warn(`Could not parse entry ${name} inside ZIP:`, fileErr);
        }
      }
    } catch (zipErr) {
      console.warn("JSZip parse failed, falling back to direct spreadsheet parse:", zipErr);
      // Fallback: try parsing file directly if it was not a valid zip
      const buf = await file.arrayBuffer();
      const wb = parseWorkbookFromBuffer(buf);
      if (wb && wb.SheetNames && wb.SheetNames.length > 0) {
        const firstSheet = wb.Sheets[wb.SheetNames[0]];
        const json = sheetToRows(firstSheet);
        if (json && json.length > 0) {
          detectedCols = Object.keys(json[0]);
          allRows = json;
        }
      }
    }
  } else {
    const buf = await file.arrayBuffer();
    const wb = parseWorkbookFromBuffer(buf);

    if (wb && wb.SheetNames && wb.SheetNames.length > 0) {
      wb.SheetNames.forEach(sheetName => {
        const sheet = wb.Sheets[sheetName];
        if (sheet) {
          const json = sheetToRows(sheet);
          if (json && json.length > 0) {
            if (detectedCols.length === 0) {
              detectedCols = Object.keys(json[0]);
            }
            allRows = allRows.concat(json);
          }
        }
      });
    }
  }

  if (allRows.length === 0) {
    throw new Error("No data rows found in the uploaded file(s). Please verify that the spreadsheet or ZIP contains valid table rows.");
  }

  return {
    rows: sanitizeSpreadsheetRows(allRows),
    columns: detectedCols.filter((c) => c !== "__proto__" && c !== "constructor" && c !== "prototype")
  };
};

/**
 * Universal Streamlined Spreadsheet Reader returning Array-of-Arrays (AOA)
 */
export const readSpreadsheetAsAoa = async (file) => {
  assertSafeUploadInput(file);
  let combinedAoa = [];
  let headerRow = null;

  const isZip = isZipFileInput(file);

  if (isZip) {
    try {
      const zip = await loadZipArchive(file);
      const allEntries = Object.keys(zip.files).filter(name => !isIgnoredZipEntry(name, zip.files[name]));

      let targetFiles = allEntries.filter(hasSpreadsheetExtension);
      if (targetFiles.length === 0) {
        targetFiles = allEntries;
      }

      for (const name of targetFiles) {
        try {
          const uint8 = await zip.files[name].async("uint8array");
          const wb = parseWorkbookFromBuffer(uint8);
          if (wb && wb.SheetNames && wb.SheetNames.length > 0) {
            wb.SheetNames.forEach(sheetName => {
              const sheet = wb.Sheets[sheetName];
              if (sheet) {
                const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: "" });
                if (rows && rows.length > 0) {
                  if (!headerRow) {
                    headerRow = rows[0];
                    combinedAoa.push(headerRow);
                    combinedAoa = combinedAoa.concat(rows.slice(1));
                  } else {
                    combinedAoa = combinedAoa.concat(rows.slice(1));
                  }
                }
              }
            });
          }
        } catch (fileErr) {
          console.warn(`Could not parse entry ${name} inside ZIP as AOA:`, fileErr);
        }
      }
    } catch (zipErr) {
      console.warn("JSZip AOA parse failed, falling back to direct parse:", zipErr);
      const buf = await file.arrayBuffer();
      const wb = parseWorkbookFromBuffer(buf);
      if (wb && wb.SheetNames && wb.SheetNames.length > 0) {
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: "" });
        if (rows && rows.length > 0) {
          combinedAoa = rows;
        }
      }
    }
  } else {
    const buf = await file.arrayBuffer();
    const wb = parseWorkbookFromBuffer(buf);
    if (wb && wb.SheetNames && wb.SheetNames.length > 0) {
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: "" });
      if (rows && rows.length > 0) {
        combinedAoa = rows;
      }
    }
  }

  return combinedAoa;
};

/**
 * Universal Workbook Reader (Returns Workbook instance + SheetNames)
 */
export const readSpreadsheetWorkbook = async (file) => {
  const isZip = isZipFileInput(file);

  if (isZip) {
    const zip = await loadZipArchive(file);
    const allEntries = Object.keys(zip.files).filter(name => !isIgnoredZipEntry(name, zip.files[name]));

    let targetFiles = allEntries.filter(hasSpreadsheetExtension);
    if (targetFiles.length === 0) {
      targetFiles = allEntries;
    }

    if (targetFiles.length === 0) {
      throw new Error("No readable files found inside the uploaded ZIP archive.");
    }

    for (const name of targetFiles) {
      try {
        const uint8 = await zip.files[name].async("uint8array");
        const wb = parseWorkbookFromBuffer(uint8);
        if (wb && wb.SheetNames && wb.SheetNames.length > 0) {
          return { workbook: wb, sheetNames: wb.SheetNames };
        }
      } catch (err) {
        console.warn(`Failed reading sheet from ${name}:`, err);
      }
    }
  }

  const buf = await file.arrayBuffer();
  const wb = parseWorkbookFromBuffer(buf);
  return { workbook: wb, sheetNames: wb.SheetNames || [] };
};

/**
 * Universal Admission Wide Workbook & ZIP Archive Parser
 * Extracts single or multiple spreadsheets from ZIP archives (including nested folders & HTML/CSV exports).
 * If multiple files/sheets exist, aggregates all records into a "Combined All Files" master sheet
 * while keeping each individual spreadsheet file accessible as its own sheet tab.
 */
export const parseAdmissionWideWorkbookBuffer = async (buffer, fileName = '', { includeCombinedSheet = true } = {}) => {
  const isZip = String(fileName || '').toLowerCase().endsWith('.zip');

  if (isZip) {
    const zip = await JSZip.loadAsync(buffer);
    const validEntries = Object.keys(zip.files).filter(name => !isIgnoredZipEntry(name, zip.files[name]));

    let targetEntries = validEntries.filter(hasSpreadsheetExtension);
    if (targetEntries.length === 0) {
      targetEntries = validEntries;
    }

    if (targetEntries.length === 0) {
      throw new Error('No readable spreadsheet or data files found inside the uploaded ZIP archive.');
    }

    if (targetEntries.length === 1) {
      const entryName = targetEntries[0];
      const entryBase = entryName.split('/').pop();
      const uint8 = await zip.files[entryName].async('uint8array');
      const wb = parseWorkbookFromBuffer(uint8);
      if (!wb || !wb.SheetNames || wb.SheetNames.length === 0) {
        throw new Error(`Could not parse valid workbook or sheets from "${entryBase}".`);
      }
      return {
        workbook: wb,
        sheetNames: wb.SheetNames,
        isZip: true,
        fileCount: 1,
        extractedFiles: [entryBase]
      };
    }

    // Multiple spreadsheets inside ZIP archive
    const combinedSheets = {};
    const combinedSheetNames = [];
    let allCombinedRows = [];

    for (const entryName of targetEntries) {
      const entryBase = entryName.split('/').pop();
      try {
        const uint8 = await zip.files[entryName].async('uint8array');
        const innerWb = parseWorkbookFromBuffer(uint8);

        if (innerWb && innerWb.SheetNames && innerWb.SheetNames.length > 0) {
          innerWb.SheetNames.forEach(sheetName => {
            const ws = innerWb.Sheets[sheetName];
            if (!ws) return;

            const baseNoExt = entryBase.replace(/\.[^/.]+$/, '');
            const cleanSheetName = innerWb.SheetNames.length === 1
              ? baseNoExt
              : `${baseNoExt} - ${sheetName}`;

            let uniqueName = cleanSheetName;
            let counter = 1;
            while (combinedSheets[uniqueName]) {
              uniqueName = `${cleanSheetName} (${counter++})`;
            }

            combinedSheets[uniqueName] = ws;
            combinedSheetNames.push(uniqueName);

            if (includeCombinedSheet) {
              const json = XLSX.utils.sheet_to_json(ws, { defval: '' });
              if (json && json.length > 0) {
                for (let j = 0; j < json.length; j++) {
                  allCombinedRows.push(json[j]);
                }
              }
            }
          });
        }
      } catch (err) {
        console.warn(`Could not parse entry "${entryName}" from ZIP:`, err);
      }
    }

    if (combinedSheetNames.length === 0) {
      throw new Error('Could not parse any valid sheets from the files in the ZIP archive.');
    }

    if (includeCombinedSheet && combinedSheetNames.length > 1 && allCombinedRows.length > 0) {
      const mergedWs = XLSX.utils.json_to_sheet(allCombinedRows);
      const mergedName = `Combined All Files (${allCombinedRows.length} rows)`;
      combinedSheets[mergedName] = mergedWs;
      combinedSheetNames.unshift(mergedName);
    }

    return {
      workbook: {
        Sheets: combinedSheets,
        SheetNames: combinedSheetNames
      },
      sheetNames: combinedSheetNames,
      isZip: true,
      fileCount: targetEntries.length,
      extractedFiles: targetEntries.map(e => e.split('/').pop())
    };
  }

  const wb = parseWorkbookFromBuffer(buffer);
  if (!wb || !wb.SheetNames || wb.SheetNames.length === 0) {
    throw new Error('Could not parse valid workbook or sheets from file.');
  }

  return {
    workbook: wb,
    sheetNames: wb.SheetNames,
    isZip: false,
    fileCount: 1,
    extractedFiles: [fileName]
  };
};

const plainHeader = (h) => String(h ?? '').toLowerCase().replace(/[^a-z0-9]/g, '');
const isCourseHeader = (h) => /^(?:[ab]?)(?:course|paper|subject)(?:code|name|title)$/.test(plainHeader(h));

/** ERP exports can have title rows above the headings: take the row that names the course column. */
export const splitHeaderRow = (aoa) => {
  const found = aoa.slice(0, 30).findIndex((row) => Array.isArray(row) && row.some(isCourseHeader));
  const at = Math.max(found, 0);
  return {
    hasCourseColumn: found !== -1,
    headers: Array.from(aoa[at] || [], (h, i) => (h ? String(h).trim() : `Column ${i + 1}`)),
    rows: aoa.slice(at + 1).filter((row) => row.some((c) => String(c ?? '').trim() !== ''))
  };
};

/** Joins several files under one heading row. Columns are matched by name, so their order may differ. */
export const combineFileRows = (aoas) => {
  const headers = [];
  const rows = [];
  aoas.filter((aoa) => aoa?.length > 0).forEach((aoa) => {
    const part = splitHeaderRow(aoa);
    const used = new Set();
    const to = part.headers.map((h) => {
      let at = headers.findIndex((x, i) => !used.has(i) && plainHeader(x) === plainHeader(h));
      if (at === -1) at = headers.push(h) - 1;
      used.add(at);
      return at;
    });
    part.rows.forEach((row) => {
      const out = new Array(headers.length).fill('');
      row.forEach((value, i) => { if (to[i] !== undefined) out[to[i]] = value; });
      rows.push(out);
    });
  });
  return { headers, rows };
};
