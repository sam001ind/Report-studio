/**
 * Seat Number Generator engine.
 *
 * Seat number = college code + 2-digit year + programme code + mode code + 3-digit serial.
 * The serial restarts at 001 for every college + programme, in this order:
 *   AEC-2 paper code (students without one go last), Female / Male / other,
 *   full name, PRN.
 *
 * Reading and numbering are separate steps, so changing the year, the mode or a
 * programme code renumbers at once without reading the workbook again.
 */
import JSZip from 'jszip';
import {
  escapeXml,
  indexToColLetters,
  listXlsxSheetNames,
  readLegacyXlsRows,
  streamReadCsvRows,
  streamReadXlsxRows
} from './excelMergerHelpers.js';
import { normalizeProgrammeName } from '../data/seatProgrammeCodes.js';

const COLUMNS = {
  programmeName: { header: 'Programme Name', required: true },
  prn: { header: 'PRN', required: true },
  fullName: { header: 'FullName', required: true },
  gender: { header: 'Gender', required: true },
  collegeCode: { header: 'CollegeOrStudyCenterCode', required: true },
  collegeName: { header: 'CollegeOrStudyCenterName', required: false },
  parentGroup: { header: 'Immediate Parent Group', required: true },
  paperCode: { header: 'PaperCode', required: true },
  paperName: { header: 'PaperName', required: false },
  oldSeat: { header: 'SeatNumber', required: false },
  eventName: { header: 'EventName', required: false }
};
export const REQUIRED_HEADERS = Object.values(COLUMNS).filter((c) => c.required).map((c) => c.header);

const AEC2_PATTERN = /AEC\s*-\s*2|AEC\s+2/;
const MISSING_AEC_SORT = 'ZZZ_MISSING';
const GENDER_RANK = { Female: 0, Male: 1 };

const headerKey = (h) => String(h ?? '').toLowerCase().replace(/[^a-z0-9]/g, '');

const extensionOf = (fileName) => String(fileName || '').split('.').pop().toLowerCase();

/** Blank -> null, whole numbers -> number (or exact digits when too long), everything else as typed. */
const cellValue = (raw, isNumeric) => {
  if (raw === undefined || raw === null) return null;
  if (typeof raw === 'string' && raw.trim() === '') return null;
  if (!isNumeric) return raw;
  const n = Number(raw);
  if (!Number.isFinite(n)) return String(raw);
  if (Number.isInteger(n) && !Number.isSafeInteger(n)) {
    return /^\d+$/.test(String(raw)) ? String(raw) : BigInt(n).toString();
  }
  return n;
};

/** Code-point order, like the original script: capitals before small letters. */
const compareText = (a, b) => (a < b ? -1 : a > b ? 1 : 0);

/** Blanks last; numeric order only when the whole column is numeric. */
const columnComparator = (values) => {
  const allNumbers = values.every((v) => v === null || typeof v === 'number');
  return (a, b) => {
    if (a === null || b === null) return (a === null) - (b === null);
    return allNumbers ? a - b : compareText(String(a), String(b));
  };
};

const listSeatSheets = async (buffer, fileName) => {
  const ext = extensionOf(fileName);
  if (ext === 'csv') return ['CSV'];
  if (ext === 'xlsx' || ext === 'xlsm') {
    const names = await listXlsxSheetNames(buffer);
    if (names.length > 0) return names;
  }
  const XLSX = await import('xlsx');
  return XLSX.read(buffer, { type: 'array', bookSheets: true }).SheetNames;
};

/** The Excel Sheet Merger writes "Merged", then "Merged_2" and so on for very large files. */
const pickDefaultSheets = (sheetNames) => {
  const merged = sheetNames.filter((n) => /^merged(_\d+)?$/i.test(n.trim()));
  return merged.length > 0 ? merged : sheetNames.slice(0, 1);
};

const openBook = async (name, buffer) => {
  const sheets = await listSeatSheets(buffer, name);
  return { name, buffer, sheets, chosen: pickDefaultSheets(sheets) };
};

/**
 * Opens an Excel/CSV file, or every Excel/CSV file inside a ZIP (in name order).
 * Returns [{ name, buffer, sheets, chosen }], where `chosen` are the sheets to read.
 */
export const openSeatWorkbooks = async (buffer, fileName) => {
  if (extensionOf(fileName) !== 'zip') return [await openBook(fileName, buffer)];
  const zip = await JSZip.loadAsync(buffer);
  const entries = Object.values(zip.files)
    .filter((e) => {
      const base = e.name.split('/').pop();
      // Skip folders, macOS extras and Excel's "~$" lock files
      return !e.dir && !e.name.startsWith('__MACOSX/') && !/^(\.|~\$)/.test(base) && /\.(xlsx|xlsm|xls|csv)$/i.test(base);
    })
    .sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
  if (entries.length === 0) throw new Error('there is no Excel or CSV file inside the ZIP.');
  const books = [];
  for (const entry of entries) {
    try {
      books.push(await openBook(entry.name, await entry.async('arraybuffer')));
    } catch (err) {
      throw new Error(`"${entry.name}" inside the ZIP: ${err.message}`, { cause: err });
    }
  }
  return books;
};

const createCollector = () => {
  const students = new Map();
  const matchedAecGroups = new Set();
  const otherAecGroups = new Set();
  const missingRequired = new Map();
  const missingOptional = new Set();
  let columnIndex = null;
  let rowCount = 0;
  let blankPrnRows = 0;
  let longNumericPrns = 0;
  let fileLabel = '';

  const onSheetHeader = (cells, sheetName) => {
    const exact = new Map();
    const loose = new Map();
    cells.forEach((cell, i) => {
      const text = String(cell ?? '').trim();
      if (text && !exact.has(text)) exact.set(text, i);
      const key = headerKey(text);
      if (key && !loose.has(key)) loose.set(key, i);
    });
    columnIndex = {};
    const missing = [];
    for (const [field, { header, required }] of Object.entries(COLUMNS)) {
      const idx = exact.get(header) ?? loose.get(headerKey(header));
      if (idx !== undefined) columnIndex[field] = idx;
      else if (required) missing.push(header);
      else missingOptional.add(header);
    }
    if (missing.length > 0) {
      missingRequired.set(`${fileLabel}Sheet "${sheetName}"`, missing);
      columnIndex = null;
    }
  };

  const onRow = (cells, numericFlags) => {
    if (!columnIndex) return;
    rowCount += 1;
    const get = (field) => {
      const i = columnIndex[field];
      return i === undefined ? null : cellValue(cells[i], Boolean(numericFlags?.[i]));
    };

    const prn = String(get('prn') ?? '').trim().replace(/\.0$/, '');
    if (!prn) {
      blankPrnRows += 1;
      return;
    }

    const programmeName = get('programmeName');
    const collegeRaw = get('collegeCode');
    const collegeCode = typeof collegeRaw === 'string' ? collegeRaw.trim() : collegeRaw;

    let student = students.get(prn);
    if (!student) {
      if (numericFlags?.[columnIndex.prn] && prn.length > 15) longNumericPrns += 1;
      student = {
        prn,
        fullName: get('fullName'),
        gender: get('gender'),
        collegeCode,
        collegeName: get('collegeName'),
        programmeName,
        eventName: get('eventName'),
        oldSeat: get('oldSeat'),
        otherOldSeats: [],
        aecPaperCode: null,
        aecPaperName: null,
        hasAec: false,
        manyAec: false,
        mixedRows: false
      };
      students.set(prn, student);
    } else if (
      String(student.collegeCode) !== String(collegeCode) ||
      (student.programmeName !== programmeName &&
        normalizeProgrammeName(student.programmeName) !== normalizeProgrammeName(programmeName))
    ) {
      student.mixedRows = true;
    }

    // Seat numbers on this PRN's later rows also count as taken in the import check
    const rowSeat = get('oldSeat');
    if (rowSeat !== null && rowSeat !== student.oldSeat && !student.otherOldSeats.includes(rowSeat)) {
      student.otherOldSeats.push(rowSeat);
    }

    const group = String(get('parentGroup') ?? '').trim();
    const groupUpper = group.toUpperCase();
    if (AEC2_PATTERN.test(groupUpper)) {
      matchedAecGroups.add(group);
      const paperCode = get('paperCode');
      if (!student.hasAec) {
        student.hasAec = true;
        student.aecPaperCode = paperCode;
        student.aecPaperName = get('paperName');
      } else if (paperCode !== null && String(paperCode) !== String(student.aecPaperCode)) {
        student.manyAec = true;
      }
    } else if (/AEC|ABILITY ENHANCEMENT/.test(groupUpper) && groupUpper.includes('2')) {
      otherAecGroups.add(group);
    }
  };

  const startFile = (label) => {
    fileLabel = label;
    columnIndex = null;
  };
  // Lets a file be read again after a failed attempt without counting its rows twice
  const getCounts = () => ({ rowCount, blankPrnRows });
  const setCounts = (counts) => {
    ({ rowCount, blankPrnRows } = counts);
  };

  const finish = () => {
    if (missingRequired.size > 0) {
      const [sheet, headers] = [...missingRequired][0];
      throw new Error(`${sheet} does not have these columns: ${headers.join(', ')}. Check the sheet and the header row number.`);
    }
    if (students.size === 0) {
      throw new Error('No student rows were found. Check the sheet and the header row number.');
    }
    return {
      students: [...students.values()],
      rowCount,
      blankPrnRows,
      longNumericPrns,
      matchedAecGroups: [...matchedAecGroups],
      otherAecGroups: [...otherAecGroups],
      missingOptional: [...missingOptional]
    };
  };

  return { onSheetHeader, onRow, startFile, getCounts, setCounts, finish };
};

const readBook = async (book, collector, { headerRow, onProgress }) => {
  const ext = extensionOf(book.name);
  const options = { headerRow, onSheetHeader: collector.onSheetHeader, onRow: collector.onRow };
  if (ext === 'csv') {
    await streamReadCsvRows(book.buffer, options);
    return;
  }
  options.sheetNames = book.chosen;
  if (ext === 'xlsx' || ext === 'xlsm') {
    const before = collector.getCounts();
    try {
      await streamReadXlsxRows(book.buffer, { ...options, onProgress });
      return;
    } catch (err) {
      console.warn(`Streaming read failed for ${book.name}, using SheetJS instead:`, err);
      collector.setCounts(before);
    }
  }
  readLegacyXlsRows(book.buffer, options);
};

/**
 * Reads the chosen sheets of all workbooks as one exam and keeps one record per
 * PRN (the first row seen, as in the script).
 */
export const readSeatStudents = async (books, { headerRow = 1, onProgress = null } = {}) => {
  const used = books.filter((b) => b.chosen.length > 0);
  const collector = createCollector();
  const emptyFiles = [];
  for (const [i, book] of used.entries()) {
    const label = used.length > 1 ? `"${book.name}": ` : '';
    collector.startFile(label);
    const before = collector.getCounts().rowCount;
    await readBook(book, collector, {
      headerRow,
      onProgress: onProgress && ((msg) => onProgress(used.length > 1 ? `File ${i + 1} of ${used.length}, ${book.name}: ${msg}` : msg))
    });
    if (collector.getCounts().rowCount === before) emptyFiles.push(book.name);
  }
  return { ...collector.finish(), fileCount: used.length, emptyFiles };
};

const withoutSyllabusYear = (name) => normalizeProgrammeName(name).replace(/-20\d\d-/, '-');

/** A code from the same programme under another syllabus year; only offered, never applied by itself. */
const suggestCode = (name, programmeCodes) => {
  const target = withoutSyllabusYear(name);
  const codes = new Set(programmeCodes.filter((e) => e.code && withoutSyllabusYear(e.name) === target).map((e) => e.code));
  return codes.size === 1 ? [...codes][0] : '';
};

const seatKey = (seat) => String(seat).trim().toUpperCase();

/**
 * Finds students whose new seat number is the old seat number of another PRN,
 * because an import would clash while that PRN still holds it.
 *
 * importStep is the order that avoids a clash: 1 = import now, 2 = after every
 * step 1 row is in, and so on. null = the students wait on each other in a
 * circle, so no order works.
 */
const findImportClashes = (students) => {
  const holders = new Map();
  for (const s of students) {
    for (const seat of [s.oldSeat, ...s.otherOldSeats]) {
      if (seat === null) continue;
      const key = seatKey(seat);
      const list = holders.get(key);
      if (!list) holders.set(key, [s]);
      else if (!list.includes(s)) list.push(s);
    }
  }

  const waitingFor = new Map(); // holder -> the students who need its old number
  const open = new Map(); // student -> holders that have not moved yet
  let ready = [];
  for (const s of students) {
    s.heldBy = (holders.get(seatKey(s.newSeat)) || []).filter((h) => h !== s);
    s.importStep = null;
    open.set(s, s.heldBy.length);
    if (s.heldBy.length === 0) ready.push(s);
    s.heldBy.forEach((h) => waitingFor.set(h, [...(waitingFor.get(h) || []), s]));
  }
  for (let step = 1; ready.length > 0; step += 1) {
    const next = [];
    for (const s of ready) {
      s.importStep = step;
      for (const w of waitingFor.get(s) || []) {
        open.set(w, open.get(w) - 1);
        if (open.get(w) === 0) next.push(w);
      }
    }
    ready = next;
  }

  return {
    safeToImport: students.filter((s) => s.heldBy.length === 0),
    importClashes: students
      .filter((s) => s.heldBy.length > 0)
      .sort((a, b) => (a.importStep ?? Infinity) - (b.importStep ?? Infinity) || 0),
    sameSeatCount: countWhere(students, (s) => s.oldSeat !== null && seatKey(s.oldSeat) === seatKey(s.newSeat))
  };
};

const countWhere = (list, test) => list.reduce((n, item) => n + (test(item) ? 1 : 0), 0);

const groupBy = (list, keyOf) => {
  const groups = new Map();
  for (const item of list) {
    const key = JSON.stringify(keyOf(item));
    const bucket = groups.get(key);
    if (bucket) bucket.push(item);
    else groups.set(key, [item]);
  }
  return [...groups.values()];
};

/**
 * Numbers the students. `ready` is false while anything would leave a student
 * without a safe, unique seat number.
 */
export const generateSeatNumbers = (source, { year, mode, programmeCodes }) => {
  const codeByName = new Map(programmeCodes.map((e) => [normalizeProgrammeName(e.name), e.code]));
  const termIdByName = new Map(programmeCodes.map((e) => [normalizeProgrammeName(e.name), e.termId]));
  const unmapped = new Map();
  const noTermId = new Map();
  let withoutCollege = 0;
  const numbered = [];

  for (const s of source.students) {
    const programmeCode = codeByName.get(normalizeProgrammeName(s.programmeName)) || '';
    if (!programmeCode) {
      const label = s.programmeName ?? '(blank programme name)';
      unmapped.set(label, (unmapped.get(label) || 0) + 1);
    }
    if (s.collegeCode === null) withoutCollege += 1;
    if (programmeCode && s.collegeCode !== null) {
      const termId = termIdByName.get(normalizeProgrammeName(s.programmeName)) || '';
      if (!termId) {
        const key = normalizeProgrammeName(s.programmeName);
        const entry = noTermId.get(key) || { name: s.programmeName, count: 0, suggestion: '' };
        entry.count += 1;
        noTermId.set(key, entry);
      }
      numbered.push({
        ...s,
        programmeCode,
        termId,
        aecStatus: s.aecPaperCode !== null ? 'Found' : 'Missing AEC-2',
        aecSort: s.aecPaperCode ?? MISSING_AEC_SORT,
        genderRank: GENDER_RANK[s.gender] ?? 2
      });
    }
  }

  const byCollege = columnComparator(numbered.map((s) => s.collegeCode));
  const byAec = columnComparator(numbered.map((s) => s.aecSort));
  const byName = columnComparator(numbered.map((s) => s.fullName));
  numbered.sort((a, b) =>
    byCollege(a.collegeCode, b.collegeCode) ||
    compareText(a.programmeCode, b.programmeCode) ||
    byAec(a.aecSort, b.aecSort) ||
    a.genderRank - b.genderRank ||
    byName(a.fullName, b.fullName) ||
    compareText(a.prn, b.prn)
  );

  const serials = new Map();
  const seats = new Set();
  const duplicateSeats = new Set();
  for (const s of numbered) {
    const prefix = `${s.collegeCode}${year}${s.programmeCode}${mode}`;
    const groupKey = JSON.stringify([String(s.collegeCode), s.programmeCode]);
    const group = serials.get(groupKey) || { count: 0, label: `${s.collegeCode} ${s.programmeCode}` };
    group.count += 1;
    serials.set(groupKey, group);
    s.newSeat = prefix + String(group.count).padStart(3, '0');
    if (seats.has(s.newSeat)) duplicateSeats.add(s.newSeat);
    seats.add(s.newSeat);
  }

  const isMissing = (s) => s.aecStatus !== 'Found';
  const counts = (list) => ({
    total: list.length,
    female: countWhere(list, (s) => s.gender === 'Female'),
    male: countWhere(list, (s) => s.gender === 'Male'),
    missing: countWhere(list, isMissing)
  });

  const programmes = groupBy(numbered, (s) => [s.programmeCode, s.programmeName])
    .map((list) => ({
      programmeCode: list[0].programmeCode,
      programmeName: list[0].programmeName,
      colleges: new Set(list.map((s) => String(s.collegeCode))).size,
      ...counts(list)
    }))
    .sort((a, b) =>
      b.total - a.total ||
      compareText(a.programmeCode, b.programmeCode) ||
      compareText(String(a.programmeName), String(b.programmeName))
    );

  const collegeProgrammes = groupBy(numbered, (s) => [s.collegeCode, s.collegeName, s.programmeCode, s.programmeName])
    .map((list) => ({
      collegeCode: list[0].collegeCode,
      collegeName: list[0].collegeName,
      programmeCode: list[0].programmeCode,
      programmeName: list[0].programmeName,
      ...counts(list),
      firstSeat: list[0].newSeat,
      lastSeat: list[list.length - 1].newSeat
    }))
    .sort((a, b) =>
      byCollege(a.collegeCode, b.collegeCode) ||
      compareText(String(a.collegeName ?? ''), String(b.collegeName ?? '')) ||
      compareText(a.programmeCode, b.programmeCode) ||
      compareText(String(a.programmeName), String(b.programmeName))
    );

  const namesByCode = new Map();
  programmes.forEach((p) => {
    const names = namesByCode.get(p.programmeCode) || new Set();
    names.add(normalizeProgrammeName(p.programmeName));
    namesByCode.set(p.programmeCode, names);
  });

  const unmappedProgrammes = [...unmapped].map(([name, count]) => ({
    name,
    count,
    suggestion: suggestCode(name, programmeCodes)
  }));

  return {
    ...findImportClashes(numbered),
    students: numbered,
    missing: numbered.filter(isMissing),
    programmes,
    collegeProgrammes,
    collegeCount: new Set(numbered.map((s) => String(s.collegeCode))).size,
    unmappedProgrammes,
    programmesWithoutTermId: [...noTermId.values()],
    withoutCollege,
    duplicateSeats: [...duplicateSeats],
    ready: unmappedProgrammes.length === 0 && withoutCollege === 0 && duplicateSeats.size === 0,
    checks: {
      over999: [...serials.values()].filter((g) => g.count > 999),
      sharedCodes: [...namesByCode].filter(([, names]) => names.size > 1).map(([code]) => code),
      manyAec: numbered.filter((s) => s.manyAec),
      mixedRows: numbered.filter((s) => s.mixedRows),
      noOldSeat: numbered.filter((s) => s.oldSeat === null),
      otherGender: numbered.filter((s) => s.genderRank === 2)
    }
  };
};

const toSheet = (name, columns, list) => ({
  name,
  headers: Object.keys(columns),
  rows: list.map((item) => Object.values(columns).map((get) => get(item)))
});

/** The four sheets of the original script, with the same names, columns and order. */
export const buildSeatSheets = (result) => {
  const student = {
    New_SeatNumber: (s) => s.newSeat,
    Old_SeatNumber: (s) => s.oldSeat,
    PRN: (s) => s.prn,
    FullName: (s) => s.fullName,
    Gender: (s) => s.gender,
    CollegeOrStudyCenterCode: (s) => s.collegeCode,
    CollegeOrStudyCenterName: (s) => s.collegeName,
    Programme_Code: (s) => s.programmeCode,
    'Programme Name': (s) => s.programmeName
  };
  const totals = {
    Female_Count: (g) => g.female,
    Male_Count: (g) => g.male,
    Missing_AEC2: (g) => g.missing
  };
  return [
    toSheet('Summary_By_Programme', {
      Programme_Code: (g) => g.programmeCode,
      'Programme Name': (g) => g.programmeName,
      Total_Students: (g) => g.total,
      Colleges: (g) => g.colleges,
      ...totals
    }, result.programmes),
    toSheet('Summary_College_Programme', {
      CollegeOrStudyCenterCode: (g) => g.collegeCode,
      CollegeOrStudyCenterName: (g) => g.collegeName,
      Programme_Code: (g) => g.programmeCode,
      'Programme Name': (g) => g.programmeName,
      Total_Students: (g) => g.total,
      ...totals,
      First_Seat: (g) => g.firstSeat,
      Last_Seat: (g) => g.lastSeat
    }, result.collegeProgrammes),
    toSheet('All_Students_Seat_List', {
      ...student,
      AEC2_PaperCode: (s) => s.aecPaperCode,
      AEC2_PaperName: (s) => s.aecPaperName,
      AEC2_Status: (s) => s.aecStatus,
      EventName: (s) => s.eventName
    }, result.students),
    toSheet('Missing_AEC2_Flagged', { ...student, AEC2_Status: (s) => s.aecStatus }, result.missing)
  ];
};

export const importStepLabel = (s) => (s.importStep === null ? 'No order works (circle)' : `Step ${s.importStep}`);

const TERM_REPORT_COLUMNS = {
  'Programme Name': (s) => s.programmeName,
  'Term Id': (s) => (/^[1-9]\d{0,14}$/.test(s.termId) ? Number(s.termId) : s.termId),
  PRN: (s) => s.prn,
  'Seat Number': (s) => s.oldSeat,
  'Manual Seat Number': (s) => s.newSeat
};

/** For the import: one row per student whose new seat number no other PRN holds. */
export const buildTermReportSheet = (result) =>
  toSheet('Term_Seat_Report', TERM_REPORT_COLUMNS, result.safeToImport);

/** The rows left out of the import, with the PRN that has the number now. */
export const buildClashSheet = (result) =>
  toSheet('Seat_Number_Clashes', {
    ...TERM_REPORT_COLUMNS,
    'Held By PRN': (s) => s.heldBy.map((h) => h.prn).join(', '),
    'Held By Name': (s) => s.heldBy.map((h) => h.fullName ?? '').join(', '),
    'New Seat Number Of Holder': (s) => s.heldBy.map((h) => h.newSeat).join(', '),
    'Import Order': importStepLabel
  }, result.importClashes);

const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const SHEET_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

// Cell styles: 0 normal, 1 text (@), 2 header (bold white on dark blue, centred)
const STYLES_XML =
  `${XML_HEAD}<styleSheet xmlns="${MAIN_NS}">` +
  '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>' +
  '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>' +
  '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
  '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill></fills>' +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
  '<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
  '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">' +
  '<alignment horizontal="center" vertical="center"/></xf></cellXfs>' +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

export const buildSeatWorkbook = async (sheets, { outputType = 'blob' } = {}) => {
  const zip = new JSZip();
  const strings = new Map();
  let stringRefs = 0;
  const textCell = (ref, value, style) => {
    let idx = strings.get(value);
    if (idx === undefined) {
      idx = strings.size;
      strings.set(value, idx);
    }
    stringRefs += 1;
    return `<c r="${ref}" s="${style}" t="s"><v>${idx}</v></c>`;
  };

  sheets.forEach(({ headers, rows }, sheetIdx) => {
    const letters = headers.map((_, c) => indexToColLetters(c));
    const prnCol = headers.indexOf('PRN');
    const range = `A1:${letters[letters.length - 1]}${rows.length + 1}`;
    const cols = headers.map((h, c) => {
      const longest = rows.slice(0, 200).reduce((max, r) => Math.max(max, String(r[c] ?? '').length), h.length);
      return `<col min="${c + 1}" max="${c + 1}" width="${Math.min(longest + 4, 60)}" customWidth="1"/>`;
    });
    const parts = [
      `${XML_HEAD}<worksheet xmlns="${MAIN_NS}"><dimension ref="${range}"/>` +
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
      `<sheetFormatPr defaultRowHeight="15"/><cols>${cols.join('')}</cols><sheetData>`,
      `<row r="1">${headers.map((h, c) => textCell(`${letters[c]}1`, h, 2)).join('')}</row>`
    ];
    rows.forEach((row, r) => {
      const cells = row.map((value, c) => {
        if (value === null || value === undefined || value === '') return '';
        const ref = `${letters[c]}${r + 2}`;
        if (typeof value === 'number') return `<c r="${ref}"><v>${value}</v></c>`;
        return textCell(ref, String(value), c === prnCol ? 1 : 0);
      });
      parts.push(`<row r="${r + 2}">${cells.join('')}</row>`);
    });
    parts.push(`</sheetData><autoFilter ref="${range}"/></worksheet>`);
    zip.file(`xl/worksheets/sheet${sheetIdx + 1}.xml`, parts.join(''));
  });

  const sst = [...strings.keys()].map((s) => `<si><t xml:space="preserve">${escapeXml(s)}</t></si>`).join('');
  zip.file('xl/sharedStrings.xml', `${XML_HEAD}<sst xmlns="${MAIN_NS}" count="${stringRefs}" uniqueCount="${strings.size}">${sst}</sst>`);
  zip.file('xl/styles.xml', STYLES_XML);
  zip.file('xl/workbook.xml',
    `${XML_HEAD}<workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets>` +
    sheets.map((s, i) => `<sheet name="${escapeXml(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') +
    '</sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels',
    `${XML_HEAD}<Relationships xmlns="${PKG_REL_NS}">` +
    sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL_NS}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
    `<Relationship Id="rId${sheets.length + 1}" Type="${REL_NS}/styles" Target="styles.xml"/>` +
    `<Relationship Id="rId${sheets.length + 2}" Type="${REL_NS}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`);
  zip.file('_rels/.rels',
    `${XML_HEAD}<Relationships xmlns="${PKG_REL_NS}"><Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file('[Content_Types].xml',
    `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    `<Override PartName="/xl/workbook.xml" ContentType="${SHEET_TYPE}.sheet.main+xml"/>` +
    `<Override PartName="/xl/styles.xml" ContentType="${SHEET_TYPE}.styles+xml"/>` +
    `<Override PartName="/xl/sharedStrings.xml" ContentType="${SHEET_TYPE}.sharedStrings+xml"/>` +
    sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${SHEET_TYPE}.worksheet+xml"/>`).join('') +
    '</Types>');

  return zip.generateAsync({
    type: outputType,
    mimeType: `${SHEET_TYPE}.sheet`,
    compression: 'DEFLATE',
    compressionOptions: { level: 3 }
  });
};
