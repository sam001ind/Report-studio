import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { detectStudentProgrammeStream, evaluateStudentFyugpEligibility } from './fyugpAuditHelpers.js';
import { getActiveFyugpRulesConfig } from '../data/fyugpRulesConfig.js';

export const STUDENT_COURSE_SOURCE_HEADERS = [
  'Faculty',
  'Program Term Name',
  'Bundle Number',
  'Course Code',
  'Course Name',
  'Section',
  'Seat Number',
  'Marks',
  'Remark',
  'PRN',
  'AM Max Marks',
  'AT Max Marks',
  'Teaching Learning Method',
  'Assessment Type',
  'Assessment Method',
  'User Name',
  'Imported on',
  'User type ( examiner/moderator/evaluator)',
  'Import type ( modified / imported)',
  'ADEC Name'
];

const ROMAN_MAP = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6, VII: 7, VIII: 8, IX: 9, X: 10 };

const normHeaderToken = (val) =>
  String(val ?? '')
    .replace(/[\u00A0\u200B\uFEFF]/g, ' ')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');

export const cleanStudentField = (val) => {
  if (val === null || val === undefined) return '';
  let str = String(val)
    .replace(/[\u00A0\u200B\uFEFF]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (/^\d+\.0+$/.test(str)) {
    str = str.replace(/\.0+$/, '');
  }
  return str;
};

export const extractSemesterBadge = (programTermName = '') => {
  const raw = String(programTermName || '').trim();
  if (!raw) return 'Unspecified Term';
  const semMatch = raw.match(/(?:SEMESTER|SEM)\s*[-:]?\s*(VIII|VII|III|IV|VI|IX|II|V|I|X|\d+)/i);
  const yrMatch = raw.match(/YEAR\s*[-:]?\s*(IV|III|II|I|V|\d+)/i);
  if (semMatch) {
    const semToken = semMatch[1].toUpperCase();
    return yrMatch ? `Yr ${yrMatch[1].toUpperCase()} · Sem ${semToken}` : `Semester ${semToken}`;
  }
  if (raw.length > 36) return `${raw.slice(0, 33)}...`;
  return raw;
};

export const extractCompactProgrammeLabel = (programTermName = '') => {
  const raw = String(programTermName || '').replace(/\s+/g, ' ').trim();
  if (!raw) return 'Unspecified Programme';

  let prog = raw
    .split(/\(\s*with\s+credits\s*\)/i)[0]
    .split(/-regular-/i)[0]
    .trim();

  prog = prog
    .replace(/^Five\s+Year\s+Integrated\s+Masters\s+Programme\s+in\s+/i, 'FYIMP ')
    .replace(/^Five\s+Year\s+Integrated\s+Programe\s+in\s+/i, 'FYIMP ')
    .replace(/^Bachelor\s+of\s+Arts\s+in\s+/i, 'BA ')
    .replace(/^Bachelor\s+of\s+Science\s+in\s+/i, 'BSc ')
    .replace(/^Bachelor\s+of\s+Commerce\s*/i, 'BCom ')
    .replace(/^Bachelor\s+of\s+Business\s+Administration\s*/i, 'BBA ')
    .replace(/^Bachelor\s+of\s+Computer\s+Application\s*/i, 'BCA ')
    .replace(/^Bachelor\s+of\s+Social\s+Work\s*/i, 'BSW ')
    .replace(/^Bachelor\s+of\s+Travel\s+and\s+Tourism\s+management/i, 'BTTM')
    .replace(/^Bachelor\s+of\s+Journalism\s+with\s+/i, 'BJMC ')
    .replace(/\s+/g, ' ')
    .trim();

  if (prog.length > 42) prog = `${prog.slice(0, 39)}...`;
  return prog || raw.slice(0, 42);
};

export const extractDistinctTermBadge = (programTermName = '') => {
  const semTag = extractSemesterBadge(programTermName);
  const progLabel = extractCompactProgrammeLabel(programTermName);
  if (!progLabel || progLabel === semTag) return semTag;
  return `${progLabel} · ${semTag}`;
};

export const getProgramTermSortWeight = (programTermName = '') => {
  const raw = String(programTermName || '').toUpperCase();
  const semMatch = raw.match(/(?:SEMESTER|SEM)\s*[-:]?\s*(VIII|VII|III|IV|VI|IX|II|V|I|X|\d+)/i);
  if (!semMatch) return 9999;
  const tok = semMatch[1];
  return ROMAN_MAP[tok] || Number(tok) || 9999;
};

// Course selection sheets may have a Semester column with just "6" or "VI"
const toTermName = (val) => {
  const text = cleanStudentField(val);
  const token = text.toUpperCase().match(/^(?:SEM(?:ESTER)?\s*[-:]?\s*)?(VIII|VII|VI|IV|V|III|II|I|[1-8])$/)?.[1];
  if (!token) return text;
  return `SEMESTER ${Object.keys(ROMAN_MAP).find((r) => r === token || ROMAN_MAP[r] === Number(token))}`;
};

export const normalizeStudentCourseEntry = (raw = {}, sourceFileOverride = '') => ({
  faculty: cleanStudentField(raw.faculty ?? raw.Faculty),
  programTermName: toTermName(raw.programTermName ?? raw.program_term_name ?? raw['Program Term Name']),
  bundleNumber: cleanStudentField(raw.bundleNumber ?? raw.bundle_number ?? raw['Bundle Number']),
  courseCode: cleanStudentField(raw.courseCode ?? raw.course_code ?? raw['Course Code']),
  courseName: cleanStudentField(raw.courseName ?? raw.course_name ?? raw['Course Name']),
  section: cleanStudentField(raw.section ?? raw.Section),
  seatNumber: cleanStudentField(raw.seatNumber ?? raw.seat_number ?? raw['Seat Number']),
  marks: cleanStudentField(raw.marks ?? raw.Marks),
  remark: cleanStudentField(raw.remark ?? raw.Remark),
  prn: cleanStudentField(raw.prn ?? raw.PRN),
  amMaxMarks: cleanStudentField(raw.amMaxMarks ?? raw.am_max_marks ?? raw['AM Max Marks']),
  atMaxMarks: cleanStudentField(raw.atMaxMarks ?? raw.at_max_marks ?? raw['AT Max Marks']),
  teachingLearningMethod: cleanStudentField(raw.teachingLearningMethod ?? raw.teaching_learning_method ?? raw['Teaching Learning Method']),
  assessmentType: cleanStudentField(raw.assessmentType ?? raw.assessment_type ?? raw['Assessment Type']),
  assessmentMethod: cleanStudentField(raw.assessmentMethod ?? raw.assessment_method ?? raw['Assessment Method']),
  userName: cleanStudentField(raw.userName ?? raw.user_name ?? raw['User Name']),
  importedOn: cleanStudentField(raw.importedOn ?? raw.imported_on ?? raw['Imported on']),
  userType: cleanStudentField(raw.userType ?? raw.user_type ?? raw['User type ( examiner/moderator/evaluator)']),
  importType: cleanStudentField(raw.importType ?? raw.import_type ?? raw['Import type ( modified / imported)']),
  adecName: cleanStudentField(raw.adecName ?? raw.adec_name ?? raw['ADEC Name']),
  sourceFile: cleanStudentField(sourceFileOverride || raw.sourceFile || raw.source_file),
  entrySignature: cleanStudentField(raw.entrySignature || raw.entry_signature)
});

export const toCompactCourseTuple = (entry = {}) => {
  const e = normalizeStudentCourseEntry(entry);
  return [
    e.faculty,
    e.programTermName,
    e.bundleNumber,
    e.courseCode,
    e.courseName,
    e.section,
    e.seatNumber,
    e.marks,
    e.remark,
    e.prn,
    e.amMaxMarks,
    e.atMaxMarks,
    e.teachingLearningMethod,
    e.assessmentType,
    e.assessmentMethod,
    e.userName,
    e.importedOn,
    e.userType,
    e.importType,
    e.adecName,
    e.sourceFile,
    e.entrySignature || buildEntrySignature(e)
  ];
};

export const fromCompactCourseTuple = (row) => {
  if (!Array.isArray(row)) return normalizeStudentCourseEntry(row);
  return normalizeStudentCourseEntry({
    faculty: row[0] || '',
    programTermName: row[1] || '',
    bundleNumber: row[2] || '',
    courseCode: row[3] || '',
    courseName: row[4] || '',
    section: row[5] || '',
    seatNumber: row[6] || '',
    marks: row[7] || '',
    remark: row[8] || '',
    prn: row[9] || '',
    amMaxMarks: row[10] || '',
    atMaxMarks: row[11] || '',
    teachingLearningMethod: row[12] || '',
    assessmentType: row[13] || '',
    assessmentMethod: row[14] || '',
    userName: row[15] || '',
    importedOn: row[16] || '',
    userType: row[17] || '',
    importType: row[18] || '',
    adecName: row[19] || '',
    sourceFile: row[20] || '',
    entrySignature: row[21] || ''
  });
};

export const buildEntrySignature = (entry = {}) => {
  const e = normalizeStudentCourseEntry(entry);
  return [
    e.prn.toUpperCase(),
    e.seatNumber.toUpperCase(),
    e.programTermName.toUpperCase(),
    e.courseCode.toUpperCase(),
    e.section.toUpperCase(),
    e.teachingLearningMethod.toUpperCase(),
    e.assessmentType.toUpperCase(),
    e.assessmentMethod.toUpperCase(),
    e.bundleNumber.toUpperCase(),
    e.userType.toUpperCase(),
    e.importType.toUpperCase(),
    e.marks.toUpperCase(),
    e.remark.toUpperCase(),
    e.importedOn.toUpperCase()
  ].join('|');
};

const FIELD_HEADER_ALIASES = {
  faculty: ['faculty'],
  programTermName: ['programtermname', 'programmetermname', 'termname', 'programterm', 'semester', 'sem'],
  bundleNumber: ['bundlenumber', 'bundleno'],
  courseCode: ['coursecode', 'papercode', 'subjectcode'],
  courseName: ['coursename', 'papername', 'subjectname'],
  section: ['section'],
  seatNumber: ['seatnumber', 'seatno', 'registernumber', 'registerno', 'regno'],
  marks: ['marks', 'mark', 'score', 'marksobtained'],
  remark: ['remark', 'remarks'],
  prn: ['prn', 'prnnumber', 'prnno', 'permanentregistrationnumber'],
  amMaxMarks: ['ammaxmarks', 'ammax', 'assessmentmethodmaxmarks'],
  atMaxMarks: ['atmaxmarks', 'atmax', 'assessmenttypemaxmarks'],
  teachingLearningMethod: ['teachinglearningmethod', 'tlm'],
  assessmentType: ['assessmenttype', 'asstype'],
  assessmentMethod: ['assessmentmethod', 'assmethod'],
  userName: ['username', 'evaluatorname'],
  importedOn: ['importedon', 'importdate'],
  userType: ['usertypeexaminermoderatorevaluator', 'usertype'],
  importType: ['importtypemodifiedimported', 'importtype'],
  adecName: ['adecname', 'adec']
};

export const detectStudentCourseColumns = (headerRow = []) => {
  const map = {};
  const tokens = (Array.isArray(headerRow) ? headerRow : []).map(normHeaderToken);

  for (const [field, aliases] of Object.entries(FIELD_HEADER_ALIASES)) {
    let matchedIdx = -1;
    for (const alias of aliases) {
      matchedIdx = tokens.findIndex((tok) => tok === alias);
      if (matchedIdx !== -1) break;
    }
    if (matchedIdx === -1 && (field === 'userType' || field === 'importType')) {
      const prefix = field === 'userType' ? 'usertype' : 'importtype';
      matchedIdx = tokens.findIndex((tok) => tok.startsWith(prefix));
    }
    map[field] = matchedIdx;
  }

  return map;
};

export const parseStudentCourseAoA = (aoa = [], sourceFileName = '') => {
  if (!Array.isArray(aoa) || aoa.length < 2) {
    return { entries: [], headerRowIndex: -1, columnMap: null };
  }

  let bestHeaderIdx = -1;
  let bestColMap = null;
  let bestScore = 0;

  for (let rIdx = 0; rIdx < Math.min(20, aoa.length); rIdx++) {
    const row = aoa[rIdx];
    if (!Array.isArray(row)) continue;
    const candidateMap = detectStudentCourseColumns(row);
    const hasStudentKey = candidateMap.prn !== -1 || candidateMap.seatNumber !== -1;
    const hasCourseKey = candidateMap.courseCode !== -1 || candidateMap.courseName !== -1;
    if (!hasStudentKey || !hasCourseKey) continue;

    const score = Object.values(candidateMap).filter((idx) => idx !== -1).length;
    if (score > bestScore) {
      bestScore = score;
      bestHeaderIdx = rIdx;
      bestColMap = candidateMap;
    }
  }

  if (bestHeaderIdx === -1 || !bestColMap || bestScore < 2) {
    return { entries: [], headerRowIndex: -1, columnMap: null };
  }

  const entries = [];
  for (let r = bestHeaderIdx + 1; r < aoa.length; r++) {
    const row = aoa[r];
    if (!Array.isArray(row)) continue;

    const rawObj = {};
    let hasAnyValue = false;
    for (const [field, idx] of Object.entries(bestColMap)) {
      if (idx === -1) {
        rawObj[field] = '';
      } else {
        const val = row[idx];
        rawObj[field] = val;
        if (val !== null && val !== undefined && String(val).trim() !== '') {
          hasAnyValue = true;
        }
      }
    }

    if (!hasAnyValue) continue;
    const entry = normalizeStudentCourseEntry(rawObj, sourceFileName);
    if (!entry.prn && !entry.seatNumber) continue;
    if (!entry.courseCode && !entry.courseName) continue;

    entry.entrySignature = buildEntrySignature(entry);
    entries.push(entry);
  }

  return {
    entries,
    headerRowIndex: bestHeaderIdx,
    columnMap: bestColMap
  };
};

export const isScientificOrMaskedId = (val) => {
  const s = String(val ?? '').trim();
  if (!s) return false;
  return /^[\d.,]+[eE][+-]?\d+$/.test(s) || /^#+$/.test(s);
};

export const analyzeStudentCourseQuality = (entries = []) => {
  let truncatedIdCount = 0;
  let sampleTruncatedId = '';
  let missingPrnCount = 0;
  let missingSeatCount = 0;

  for (let i = 0; i < entries.length; i++) {
    const e = entries[i];
    if (!e.prn) missingPrnCount += 1;
    if (!e.seatNumber) missingSeatCount += 1;
    if (isScientificOrMaskedId(e.prn)) {
      truncatedIdCount += 1;
      if (!sampleTruncatedId) sampleTruncatedId = e.prn;
    } else if (isScientificOrMaskedId(e.seatNumber)) {
      truncatedIdCount += 1;
      if (!sampleTruncatedId) sampleTruncatedId = e.seatNumber;
    }
  }

  return {
    truncatedIdCount,
    sampleTruncatedId,
    missingPrnCount,
    missingSeatCount
  };
};

const extractSmartCellValue = (cell) => {
  if (!cell || typeof cell !== 'object') return '';
  if (cell.t === 's' || cell.t === 'str' || cell.t === 'b') {
    return String(cell.v ?? '');
  }
  if (cell.t === 'd' || cell.v instanceof Date) {
    return cell.w ? String(cell.w) : String(cell.v ?? '');
  }
  if (cell.t === 'n' && typeof cell.v === 'number') {
    const fmt = cell.w !== undefined && cell.w !== null ? String(cell.w) : '';
    const isScientific = /[eE][+-]?\d+/.test(fmt);
    const isHashes = /^#+$/.test(fmt.trim());
    const looksLikeDateOrTime =
      fmt !== '' && /[\/\-:]|\b(?:AM|PM)\b/i.test(fmt) && cell.v > 0 && cell.v < 150000;
    if (looksLikeDateOrTime) return fmt;

    const exactNumberText = () => {
      if (Number.isInteger(cell.v)) {
        return Math.abs(cell.v) >= 1e21
          ? cell.v.toLocaleString('fullwide', { useGrouping: false })
          : String(cell.v);
      }
      return String(cell.v);
    };

    if (isScientific || isHashes || fmt === '') {
      return exactNumberText();
    }
    // Preserve full digits if large integer formatted with commas/grouping (e.g. 2,025,012,600,001,001)
    if (Number.isInteger(cell.v) && Math.abs(cell.v) >= 1000000000 && !/^\d+$/.test(fmt)) {
      return exactNumberText();
    }
    return fmt;
  }
  return cell.w !== undefined ? String(cell.w) : String(cell.v ?? '');
};

/**
 * Extracts a worksheet into a 2D Array-of-Arrays preserving exact 16-digit numeric PRNs / Seat Numbers
 * (never collapsing Excel General-formatted integers into "2.02501E+15" or "###") while keeping dates formatted.
 */
export const extractSmartAoAFromWorksheet = (ws) => {
  if (!ws || !ws['!ref']) return [];
  const range = XLSX.utils.decode_range(ws['!ref']);
  const numRows = range.e.r - range.s.r + 1;
  const numCols = range.e.c - range.s.c + 1;
  const denseData = Array.isArray(ws['!data']) ? ws['!data'] : null;

  const aoa = new Array(numRows);
  for (let rIdx = 0; rIdx < numRows; rIdx++) {
    const r = range.s.r + rIdx;
    const rowArr = new Array(numCols);
    const denseRow = denseData ? denseData[r] : (Array.isArray(ws[r]) ? ws[r] : null);

    if (denseRow) {
      for (let cIdx = 0; cIdx < numCols; cIdx++) {
        rowArr[cIdx] = extractSmartCellValue(denseRow[range.s.c + cIdx]);
      }
    } else {
      for (let cIdx = 0; cIdx < numCols; cIdx++) {
        const addr = XLSX.utils.encode_cell({ r, c: range.s.c + cIdx });
        rowArr[cIdx] = extractSmartCellValue(ws[addr]);
      }
    }
    aoa[rIdx] = rowArr;
  }

  // Propagate vertical Excel merges (e.g. merged PRN / Seat Number across a student's course rows)
  const merges = Array.isArray(ws['!merges']) ? ws['!merges'] : [];
  for (const m of merges) {
    if (!m || !m.s || !m.e) continue;
    if (m.e.r <= m.s.r) continue;
    const topIdx = m.s.r - range.s.r;
    const botIdx = Math.min(m.e.r - range.s.r, numRows - 1);
    const colStart = Math.max(m.s.c - range.s.c, 0);
    const colEnd = Math.min(m.e.c - range.s.c, numCols - 1);
    if (topIdx < 0 || topIdx >= numRows) continue;

    for (let cIdx = colStart; cIdx <= colEnd; cIdx++) {
      const anchorVal = aoa[topIdx]?.[cIdx];
      if (!anchorVal) continue;
      for (let rIdx = topIdx + 1; rIdx <= botIdx; rIdx++) {
        if (!aoa[rIdx][cIdx]) {
          aoa[rIdx][cIdx] = anchorVal;
        }
      }
    }
  }

  return aoa;
};

export const extractStudentCoursesFromWorkbook = (workbook, fileName = '') => {
  if (!workbook || !Array.isArray(workbook.SheetNames)) {
    return { entries: [], sheetsProcessed: 0 };
  }

  const candidateSheetNames = workbook.SheetNames.filter(
    (s) => s !== 'Instructions_Guide' && !s.startsWith('Combined All Files (')
  );
  const useSheetSuffix = candidateSheetNames.length > 1;

  const allEntries = [];
  let sheetsProcessed = 0;

  for (const sheetName of candidateSheetNames) {
    const ws = workbook.Sheets[sheetName];
    if (!ws) continue;

    const sourceLabel = useSheetSuffix && fileName ? `${fileName} (${sheetName})` : (fileName || sheetName);
    const aoa = extractSmartAoAFromWorksheet(ws);
    const parsed = parseStudentCourseAoA(aoa, sourceLabel);
    if (parsed.entries.length > 0) {
      sheetsProcessed += 1;
      for (let i = 0; i < parsed.entries.length; i++) {
        allEntries.push(parsed.entries[i]);
      }
    }
  }

  return { entries: allEntries, sheetsProcessed };
};

const XML_ENTITY_MAP = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'"
};

const decodeXmlEntities = (str) => {
  if (!str || str.indexOf('&') === -1) return str || '';
  return str.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, tok) => {
    if (tok[0] === '#') {
      const code = tok[1] === 'x' || tok[1] === 'X'
        ? parseInt(tok.slice(2), 16)
        : parseInt(tok.slice(1), 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : '';
    }
    return XML_ENTITY_MAP[tok] ?? '';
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

const extractXmlTextTags = (xmlFrag) => {
  if (!xmlFrag) return '';
  let out = '';
  const re = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
  let m;
  while ((m = re.exec(xmlFrag)) !== null) {
    out += decodeXmlEntities(m[1]);
  }
  return out;
};

const parseXmlRowCells = (rowInnerXml, sharedStrings) => {
  const row = [];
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
    if (inner) {
      const typeMatch = /\bt="([^"]+)"/.exec(attrs);
      const cellType = typeMatch ? typeMatch[1] : '';
      if (cellType === 'inlineStr') {
        val = extractXmlTextTags(inner);
      } else if (cellType === 's') {
        const vMatch = /<v>([\s\S]*?)<\/v>/.exec(inner);
        if (vMatch) {
          const sIdx = parseInt(vMatch[1].trim(), 10);
          val = Number.isFinite(sIdx) && sharedStrings[sIdx] !== undefined ? sharedStrings[sIdx] : '';
        }
      } else {
        const vMatch = /<v>([\s\S]*?)<\/v>/.exec(inner);
        if (vMatch) {
          val = decodeXmlEntities(vMatch[1]);
        } else if (inner.indexOf('<t') !== -1) {
          val = extractXmlTextTags(inner);
        }
      }
    }
    row[colIdx] = val;
  }
  return row;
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
      const end = carry.indexOf('</si>', start);
      if (end === -1) break;
      const siBody = carry.slice(start, end);
      sharedStrings.push(extractXmlTextTags(siBody));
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

/**
 * Memory-efficient streaming OOXML (.xlsx) parser using JSZip internalStream.
 * Avoids decompressing 300 MB+ sheet XMLs or allocating millions of SheetJS cell objects in RAM.
 */
export const streamExtractStudentCoursesFromXlsxBuffer = async (
  buffer,
  fileName = '',
  onProgress = null
) => {
  const zip = await JSZip.loadAsync(buffer);
  const allSheets = await resolveXlsxSheetTargets(zip);
  const candidateSheets = allSheets.filter(
    (s) => s.name !== 'Instructions_Guide' && !s.name.startsWith('Combined All Files (')
  );
  if (candidateSheets.length === 0) {
    return { entries: [], sheetsProcessed: 0, fallbackRecommended: true };
  }

  const sharedStrings = await streamReadSharedStrings(zip.file('xl/sharedStrings.xml'));
  const useSheetSuffix = candidateSheets.length > 1;
  const internPool = new Map();
  const intern = (val) => {
    const s = cleanStudentField(val);
    if (!s) return '';
    const existing = internPool.get(s);
    if (existing !== undefined) return existing;
    if (internPool.size < 25000) {
      internPool.set(s, s);
    }
    return s;
  };

  const allEntries = [];
  let sheetsProcessed = 0;
  let hasMerges = false;

  for (const sheet of candidateSheets) {
    const zipEntry = zip.file(sheet.path);
    if (!zipEntry) continue;

    const sourceLabel = intern(useSheetSuffix && fileName ? `${fileName} (${sheet.name})` : (fileName || sheet.name));
    const dec = new TextDecoder('utf-8');
    let carry = '';
    let headerFound = false;
    let colMap = null;
    const headerProbeRows = [];
    let sheetEntriesCount = 0;

    const emitDataRow = (cells) => {
      const prn = colMap.prn !== -1 ? cleanStudentField(cells[colMap.prn]) : '';
      const seatNumber = colMap.seatNumber !== -1 ? cleanStudentField(cells[colMap.seatNumber]) : '';
      if (!prn && !seatNumber) return;

      const courseCode = colMap.courseCode !== -1 ? intern(cells[colMap.courseCode]) : '';
      const courseName = colMap.courseName !== -1 ? intern(cells[colMap.courseName]) : '';
      const programTermName = colMap.programTermName !== -1 ? intern(toTermName(cells[colMap.programTermName])) : '';
      if (!courseCode && !courseName && !programTermName) return;

      const entry = {
        faculty: colMap.faculty !== -1 ? intern(cells[colMap.faculty]) : '',
        programTermName,
        bundleNumber: colMap.bundleNumber !== -1 ? cleanStudentField(cells[colMap.bundleNumber]) : '',
        courseCode,
        courseName,
        section: colMap.section !== -1 ? intern(cells[colMap.section]) : '',
        seatNumber,
        marks: colMap.marks !== -1 ? cleanStudentField(cells[colMap.marks]) : '',
        remark: colMap.remark !== -1 ? intern(cells[colMap.remark]) : '',
        prn,
        amMaxMarks: colMap.amMaxMarks !== -1 ? intern(cells[colMap.amMaxMarks]) : '',
        atMaxMarks: colMap.atMaxMarks !== -1 ? intern(cells[colMap.atMaxMarks]) : '',
        teachingLearningMethod: colMap.teachingLearningMethod !== -1 ? intern(cells[colMap.teachingLearningMethod]) : '',
        assessmentType: colMap.assessmentType !== -1 ? intern(cells[colMap.assessmentType]) : '',
        assessmentMethod: colMap.assessmentMethod !== -1 ? intern(cells[colMap.assessmentMethod]) : '',
        userName: colMap.userName !== -1 ? intern(cells[colMap.userName]) : '',
        importedOn: colMap.importedOn !== -1 ? intern(cells[colMap.importedOn]) : '',
        userType: colMap.userType !== -1 ? intern(cells[colMap.userType]) : '',
        importType: colMap.importType !== -1 ? intern(cells[colMap.importType]) : '',
        adecName: colMap.adecName !== -1 ? intern(cells[colMap.adecName]) : '',
        sourceFile: sourceLabel,
        entrySignature: ''
      };
      entry.entrySignature = buildEntrySignature(entry);
      allEntries.push(entry);
      sheetEntriesCount += 1;
    };

    const resolveHeaderFromProbe = () => {
      let bestIdx = -1;
      let bestMap = null;
      let bestScore = 0;
      for (let i = 0; i < headerProbeRows.length; i++) {
        const candidateMap = detectStudentCourseColumns(headerProbeRows[i]);
        const hasStudentKey = candidateMap.prn !== -1 || candidateMap.seatNumber !== -1;
        const hasCourseKey = candidateMap.courseCode !== -1 || candidateMap.courseName !== -1;
        if (!hasStudentKey || !hasCourseKey) continue;
        const score = Object.values(candidateMap).filter((idx) => idx !== -1).length;
        if (score > bestScore) {
          bestScore = score;
          bestIdx = i;
          bestMap = candidateMap;
        }
      }
      if (bestIdx !== -1 && bestMap && bestScore >= 2) {
        colMap = bestMap;
        headerFound = true;
        for (let r = bestIdx + 1; r < headerProbeRows.length; r++) {
          emitDataRow(headerProbeRows[r]);
        }
        headerProbeRows.length = 0;
      }
    };

    const processRowXml = (rowInnerXml) => {
      const cells = parseXmlRowCells(rowInnerXml, sharedStrings);
      if (cells.length === 0) return;

      if (!headerFound) {
        headerProbeRows.push(cells);
        const quickMap = detectStudentCourseColumns(cells);
        const quickScore = Object.values(quickMap).filter((idx) => idx !== -1).length;
        const hasKeys = (quickMap.prn !== -1 || quickMap.seatNumber !== -1) &&
          (quickMap.courseCode !== -1 || quickMap.courseName !== -1);
        if ((hasKeys && quickScore >= 6) || headerProbeRows.length >= 20) {
          resolveHeaderFromProbe();
        }
        return;
      }

      emitDataRow(cells);
    };

    const flushCarry = (isFinal = false) => {
      if (carry.indexOf('<mergeCells') !== -1) {
        hasMerges = true;
      }
      let pos = 0;
      while (true) {
        const rowStart = carry.indexOf('<row', pos);
        if (rowStart === -1) break;
        const openEnd = carry.indexOf('>', rowStart);
        if (openEnd === -1) break;
        if (carry[openEnd - 1] === '/') {
          pos = openEnd + 1;
          continue;
        }
        const rowEnd = carry.indexOf('</row>', openEnd);
        if (rowEnd === -1) break;
        processRowXml(carry.slice(openEnd + 1, rowEnd));
        pos = rowEnd + 6;
      }
      if (pos > 0) {
        carry = carry.slice(pos);
      } else if (!isFinal && carry.length > 262144 && carry.indexOf('<row') === -1) {
        // Discard non-row preamble/trailer (styles, sheetViews, etc.) to keep buffer tiny
        carry = carry.slice(-1024);
      }
      if (isFinal) {
        if (!headerFound && headerProbeRows.length > 0) {
          resolveHeaderFromProbe();
        }
        carry = '';
      }
    };

    let chunkCounter = 0;
    await new Promise((resolve, reject) => {
      const stream = zipEntry.internalStream('uint8array');
      stream.on('data', (chunk) => {
        carry += dec.decode(chunk, { stream: true });
        flushCarry(false);
        chunkCounter += 1;
        if (typeof onProgress === 'function' && chunkCounter % 64 === 0) {
          onProgress({ parsedRows: allEntries.length, sheetName: sheet.name });
        }
      });
      stream.on('end', () => {
        carry += dec.decode();
        flushCarry(true);
        resolve();
      });
      stream.on('error', reject);
      stream.resume();
    });

    if (sheetEntriesCount > 0) {
      sheetsProcessed += 1;
    }
  }

  return {
    entries: allEntries,
    sheetsProcessed,
    hasMerges,
    fallbackRecommended: allEntries.length === 0
  };
};

const ensureNormalizedEntry = (raw) => {
  if (
    raw &&
    typeof raw === 'object' &&
    typeof raw.entrySignature === 'string' &&
    raw.entrySignature !== '' &&
    typeof raw.prn === 'string' &&
    typeof raw.seatNumber === 'string'
  ) {
    return raw;
  }
  const item = normalizeStudentCourseEntry(raw);
  item.entrySignature = item.entrySignature || buildEntrySignature(item);
  return item;
};

export const mergeStudentCourseEntries = (existingEntries = [], incomingEntries = []) => {
  const sigSet = new Set();
  const merged = [];

  for (let i = 0; i < existingEntries.length; i++) {
    const item = ensureNormalizedEntry(existingEntries[i]);
    const sig = item.entrySignature;
    if (sigSet.has(sig)) continue;
    sigSet.add(sig);
    merged.push(item);
  }

  const addedEntries = [];
  let addedCount = 0;
  let duplicateCount = 0;

  for (let i = 0; i < incomingEntries.length; i++) {
    const item = ensureNormalizedEntry(incomingEntries[i]);
    const sig = item.entrySignature;
    if (sigSet.has(sig)) {
      duplicateCount += 1;
      continue;
    }
    sigSet.add(sig);
    merged.push(item);
    addedEntries.push(item);
    addedCount += 1;
  }

  return {
    entries: merged,
    addedEntries,
    addedCount,
    duplicateCount
  };
};

/**
 * Parses tab-separated (copied directly from Excel) or CSV text into normalized entries.
 * Automatically detects header rows OR treats 20-column headerless paste using STUDENT_COURSE_SOURCE_HEADERS.
 */
export const parseDelimitedCourseText = (rawText = '', sourceLabel = 'Bulk Paste') => {
  const lines = String(rawText || '')
    .split(/\r?\n/)
    .map((line) => line.replace(/\r/g, ''))
    .filter((line) => line.trim() !== '');

  if (lines.length === 0) return [];

  const usesTabs = lines.some((l) => l.includes('\t'));
  const aoa = usesTabs
    ? lines.map((l) => l.split('\t'))
    : XLSX.utils.sheet_to_json(XLSX.read(rawText, { type: 'string', raw: true }).Sheets.Sheet1 || {}, {
        header: 1,
        defval: '',
        raw: false
      });

  if (!Array.isArray(aoa) || aoa.length === 0) return [];

  const parsedWithHeader = parseStudentCourseAoA(aoa, sourceLabel);
  if (parsedWithHeader.entries.length > 0) {
    return parsedWithHeader.entries;
  }

  // Fallback: assume exact 20-column source order without header row
  const prefixed = [STUDENT_COURSE_SOURCE_HEADERS, ...aoa];
  return parseStudentCourseAoA(prefixed, sourceLabel).entries;
};

/**
 * Removes entries whose signature appears in signaturesToRemove (Set or Array).
 */
export const removeEntriesBySignatures = (entries = [], signaturesToRemove) => {
  const removeSet =
    signaturesToRemove instanceof Set
      ? signaturesToRemove
      : new Set(Array.isArray(signaturesToRemove) ? signaturesToRemove : []);

  const remaining = [];
  let removedCount = 0;

  for (let i = 0; i < entries.length; i++) {
    const item = ensureNormalizedEntry(entries[i]);
    if (removeSet.has(item.entrySignature)) {
      removedCount += 1;
      continue;
    }
    remaining.push(item);
  }

  return { remaining, removedCount };
};

export const removeEntriesBySourceFiles = (entries = [], sourceFilesToRemove = []) => {
  const removeSet = new Set(Array.isArray(sourceFilesToRemove) ? sourceFilesToRemove : []);
  const remaining = [];
  let removedCount = 0;

  for (let i = 0; i < entries.length; i++) {
    const item = ensureNormalizedEntry(entries[i]);
    const label = item.sourceFile || 'Unspecified Upload Batch';
    if (removeSet.has(label) || (item.sourceFile === '' && removeSet.has(''))) {
      removedCount += 1;
      continue;
    }
    remaining.push(item);
  }

  return { remaining, removedCount };
};

/**
 * Aggregates raw student-course entries by unique PRN (default, unifying students across
 * Semester III college/programme seat changes) or PRN + Seat Number pair.
 *
 * @param {Array} entries
 * @param {'prn_only' | 'prn_seat'} groupMode
 */
export const aggregateCoursesByStudent = (entries = [], groupMode = 'prn_only') => {
  const prnKnownSeatMap = new Map();
  if (groupMode === 'prn_seat') {
    for (let i = 0; i < entries.length; i++) {
      const e = entries[i];
      if (e.prn && e.seatNumber) {
        const prnUp = e.prn.toUpperCase();
        if (!prnKnownSeatMap.has(prnUp)) {
          prnKnownSeatMap.set(prnUp, new Set());
        }
        prnKnownSeatMap.get(prnUp).add(e.seatNumber.toUpperCase());
      }
    }
  }

  const studentsMap = new Map();

  for (let i = 0; i < entries.length; i++) {
    const e = ensureNormalizedEntry(entries[i]);
    const prnKey = e.prn.toUpperCase();
    let seatKey = e.seatNumber.toUpperCase();

    if (groupMode === 'prn_seat' && prnKey && !seatKey) {
      const known = prnKnownSeatMap.get(prnKey);
      if (known && known.size === 1) {
        seatKey = Array.from(known)[0];
      }
    }

    const studentKey =
      groupMode === 'prn_only' && prnKey
        ? `PRN:${prnKey}`
        : `PAIR:${prnKey}||${seatKey}`;

    let student = studentsMap.get(studentKey);
    if (!student) {
      student = {
        studentKey,
        prn: e.prn || '',
        seatNumber: e.seatNumber || '',
        seatNumbersSet: new Set(),
        facultiesSet: new Set(),
        adecNamesSet: new Set(),
        programTermsSet: new Set(),
        sourceFilesSet: new Set(),
        coursesMap: new Map(),
        totalEntries: 0
      };
      studentsMap.set(studentKey, student);
    }

    if (!student.prn && e.prn) student.prn = e.prn;
    if (!student.seatNumber && e.seatNumber) student.seatNumber = e.seatNumber;
    if (e.seatNumber) student.seatNumbersSet.add(e.seatNumber);
    if (e.faculty) student.facultiesSet.add(e.faculty);
    if (e.adecName) student.adecNamesSet.add(e.adecName);
    if (e.programTermName) student.programTermsSet.add(e.programTermName);
    if (e.sourceFile) student.sourceFilesSet.add(e.sourceFile);
    student.totalEntries += 1;

    const termName = e.programTermName || 'Unspecified Programme Term';
    const courseIdentity = `${termName.toUpperCase()}||${(e.courseCode || e.courseName).toUpperCase()}`;

    let courseRec = student.coursesMap.get(courseIdentity);
    if (!courseRec) {
      courseRec = {
        courseKey: courseIdentity,
        programTermName: termName,
        semesterBadge: extractSemesterBadge(termName),
        termShortLabel: extractDistinctTermBadge(termName),
        programmeShort: extractCompactProgrammeLabel(termName),
        courseCode: e.courseCode,
        courseName: e.courseName,
        faculty: e.faculty,
        section: e.section,
        seatNumber: e.seatNumber,
        amMaxMarks: e.amMaxMarks,
        atMaxMarks: e.atMaxMarks,
        adecName: e.adecName,
        entries: []
      };
      student.coursesMap.set(courseIdentity, courseRec);
    }

    if (!courseRec.courseName && e.courseName) courseRec.courseName = e.courseName;
    if (!courseRec.section && e.section) courseRec.section = e.section;
    if (!courseRec.amMaxMarks && e.amMaxMarks) courseRec.amMaxMarks = e.amMaxMarks;
    if (!courseRec.atMaxMarks && e.atMaxMarks) courseRec.atMaxMarks = e.atMaxMarks;

    courseRec.entries.push(e);
  }

  const students = [];
  for (const s of studentsMap.values()) {
    const courses = Array.from(s.coursesMap.values()).map((c) => {
      const latestEntry = c.entries[c.entries.length - 1] || {};
      const methodsSummary = Array.from(
        new Set(
          c.entries
            .map((en) =>
              [en.teachingLearningMethod, en.assessmentType, en.assessmentMethod]
                .filter(Boolean)
                .join(' / ')
            )
            .filter(Boolean)
        )
      ).join(' | ');

      const marksSummary = c.entries
        .map((en) => {
          const label = [en.assessmentType || en.teachingLearningMethod, en.userType].filter(Boolean).join('·');
          return label ? `${label}: ${en.marks || '-'}` : en.marks || '-';
        })
        .filter(Boolean)
        .join(' | ');

      return {
        ...c,
        latestMarks: latestEntry.marks || '',
        latestRemark: latestEntry.remark || '',
        latestUserType: latestEntry.userType || '',
        latestImportType: latestEntry.importType || '',
        latestBundleNumber: latestEntry.bundleNumber || '',
        methodsSummary,
        marksSummary
      };
    });

    courses.sort((a, b) => {
      const wa = getProgramTermSortWeight(a.programTermName);
      const wb = getProgramTermSortWeight(b.programTermName);
      if (wa !== wb) return wa - wb;
      const termCmp = a.programTermName.localeCompare(b.programTermName);
      if (termCmp !== 0) return termCmp;
      return a.courseCode.localeCompare(b.courseCode);
    });

    const termMap = new Map();
    for (const c of courses) {
      if (!termMap.has(c.programTermName)) {
        termMap.set(c.programTermName, {
          programTermName: c.programTermName,
          semesterBadge: c.semesterBadge,
          termShortLabel: c.termShortLabel || extractDistinctTermBadge(c.programTermName),
          programmeShort: c.programmeShort || extractCompactProgrammeLabel(c.programTermName),
          seatNumbersSet: new Set(),
          facultiesSet: new Set(),
          courses: []
        });
      }
      const termRec = termMap.get(c.programTermName);
      for (const en of c.entries) {
        if (en.seatNumber) termRec.seatNumbersSet.add(en.seatNumber);
        if (en.faculty) termRec.facultiesSet.add(en.faculty);
      }
      termRec.courses.push(c);
    }

    const termsBreakdown = Array.from(termMap.values()).map((tb) => ({
      programTermName: tb.programTermName,
      semesterBadge: tb.semesterBadge,
      termShortLabel: tb.termShortLabel,
      programmeShort: tb.programmeShort,
      seatNumbers: Array.from(tb.seatNumbersSet),
      faculties: Array.from(tb.facultiesSet),
      courses: tb.courses
    }));
    const programTerms = termsBreakdown.map((t) => t.programTermName);
    const faculties = Array.from(s.facultiesSet);

    students.push({
      studentKey: s.studentKey,
      prn: s.prn,
      seatNumber: s.seatNumber,
      seatNumbers: Array.from(s.seatNumbersSet),
      faculty: faculties[0] || '',
      faculties,
      adecNames: Array.from(s.adecNamesSet),
      sourceFiles: Array.from(s.sourceFilesSet),
      programTerms,
      termsBreakdown,
      courses,
      totalTerms: programTerms.length,
      totalCourses: courses.length,
      totalEntries: s.totalEntries
    });
  }

  students.sort((a, b) => {
    const prnCmp = a.prn.localeCompare(b.prn, undefined, { numeric: true });
    if (prnCmp !== 0) return prnCmp;
    return a.seatNumber.localeCompare(b.seatNumber, undefined, { numeric: true });
  });

  return students;
};

const forceTextColumnsOnSheet = (ws, textColIndices = []) => {
  if (!ws || !ws['!ref']) return;
  const range = XLSX.utils.decode_range(ws['!ref']);
  const colSet = new Set(textColIndices);
  for (let r = range.s.r + 1; r <= range.e.r; r++) {
    for (const c of colSet) {
      const addr = XLSX.utils.encode_cell({ r, c });
      if (ws[addr] && ws[addr].v !== '') {
        ws[addr].t = 's';
        ws[addr].v = String(ws[addr].v);
        ws[addr].z = '@';
      }
    }
  }
};

const buildDynamicFoundationAndMandatoryCols = (audit, cfg, { reportStyle = false } = {}) => {
  // Headers use the standard targets, so students with waived credits stay in the same columns
  const bRules = audit?.standardRules || cfg?.baseRules || {};
  const fCats = audit?.foundationCategories || cfg?.courseClassification?.foundationCategories || [];
  const fCreds = audit?.foundationCredits || {};
  const cols = {};
  cols[reportStyle ? `Foundation (${bRules.FOUNDATION_TOTAL_CREDITS ?? 39})` : `Foundation Total (${bRules.FOUNDATION_TOTAL_CREDITS ?? 39})`] = audit ? audit.foundationTotal : '';
  for (let i = 0; i < fCats.length; i++) {
    const fc = fCats[i];
    const target = fc.minCredits !== undefined ? fc.minCredits + (fc.waivedCredits || 0) : bRules.FOUNDATION_BREAKDOWN?.[fc.code] ?? 0;
    cols[`${fc.code} (${target})`] = audit ? (fCreds[fc.code] ?? 0) : '';
  }

  const mRules = Array.isArray(cfg?.mandatoryCourses) ? cfg.mandatoryCourses.filter((r) => r.enabled !== false) : [];
  const isDefaultSingleKks = mRules.length === 1 && mRules[0].id === 'kks_mdc';
  if (isDefaultSingleKks) {
    cols[reportStyle ? 'KKS Met (MDC 3)' : 'KKS Met'] = audit ? (audit.hasKks ? 'Yes' : 'No') : '';
    cols[reportStyle ? 'KKS Course Code' : 'KKS Course'] = audit ? (audit.kksCourses?.map((k) => k.courseCode).filter(Boolean).join(', ') || '-') : '';
  } else if (mRules.length > 0) {
    const mStatus = audit?.mandatoryStatus || [];
    cols['Mandatory Rules Met'] = audit ? (audit.allMandatory3YrMet ? 'Yes' : 'No') : '';
    for (let i = 0; i < mRules.length; i++) {
      const rule = mRules[i];
      const ms = mStatus.find((m) => m.id === rule.id);
      cols[`${rule.name} (${rule.allowedCategories?.length ? rule.allowedCategories.join('/') : 'Any'})`] = audit
        ? ms?.exempt
          ? 'Exempt'
          : ms?.met
            ? `Yes${ms.matchedCourses?.length ? ` (${ms.matchedCourses.map((c) => c.courseCode).filter(Boolean).join(', ')})` : ''}`
            : `No (${ms?.matchedCount ?? 0}/${rule.minCourses})`
        : '';
    }
  }
  return cols;
};

const formatSemesterPaperCheck = (audit) => {
  const sp = audit?.semesterPaperStatus;
  if (!sp?.configured) return 'No rules set';
  const allowed = [sp.hasException ? `Exception: ${sp.exceptionText}` : '', audit.creditWaiverText].filter(Boolean).join('; ');
  if (sp.hasViolation) return allowed ? `${sp.summaryText} | ${allowed}` : sp.summaryText;
  if (allowed) return allowed;
  return sp.semesters.length > 0 ? 'OK' : '-';
};

const buildRestrictionExportCols = (audit) => {
  const cr = audit?.courseRestrictions;
  if (!cr || !cr.hasAnyFlag) {
    return {
      'Programme-Paper Restriction Status': audit ? 'Clear' : '',
      'Restricted / Flagged Courses': audit ? '-' : '',
      'University Permission (PRN Ref / Remarks)': audit ? '-' : ''
    };
  }
  const status = cr.hasUnpermittedViolation
    ? 'FLAGGED — Restricted Paper'
    : 'University Permitted (PRN Flagged)';
  const refParts = cr.flags.map((f) => {
    const pairPrefix = Array.isArray(f.conflictPairs) && f.conflictPairs.length > 0
      ? `${f.conflictPairs.join(', ')}: `
      : '';
    if (f.hasUniversityPermission && f.permission) {
      const p = f.permission;
      const head = p.orderRef ? `Permitted (${p.orderRef})` : 'Permitted';
      return p.note ? `${pairPrefix}${head} — ${p.note}` : `${pairPrefix}${head}`;
    }
    return `No University Permission (${pairPrefix}${f.ruleName})`;
  });
  return {
    'Programme-Paper Restriction Status': status,
    'Restricted / Flagged Courses': cr.flaggedCourseCodes.join(', ') || '-',
    'University Permission (PRN Ref / Remarks)': refParts.join(' | ') || '-'
  };
};

const EXCEL_MAX_CELL_CHARS = 32000;
export const DEFAULT_MAX_RAW_DETAIL_ROWS = 50000;

export const safeExcelCell = (val) => {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number' || typeof val === 'boolean') return val;
  // eslint-disable-next-line no-control-regex
  const cleaned = String(val).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
  return cleaned.length > EXCEL_MAX_CELL_CHARS
    ? `${cleaned.slice(0, EXCEL_MAX_CELL_CHARS - 16)}... [truncated]`
    : cleaned;
};

export const sanitizeSheetRows = (rows = []) =>
  rows.map((row) => {
    if (!row || typeof row !== 'object') return row;
    const out = {};
    const keys = Object.keys(row);
    for (let i = 0; i < keys.length; i++) {
      const k = keys[i];
      out[k] = safeExcelCell(row[k]);
    }
    return out;
  });

export const triggerWorkbookDownload = (wb, filename) => {
  const safeName = String(filename || 'OpsGrid_Export.xlsx').replace(/[\\/:*?"<>|]+/g, '_');
  if (typeof document === 'undefined' || typeof Blob === 'undefined' || typeof URL === 'undefined' || !URL.createObjectURL) {
    XLSX.writeFile(wb, safeName);
    return;
  }
  const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true });
  const blob = new Blob([wbout], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = safeName;
  link.rel = 'noopener';
  document.body.appendChild(link);
  link.click();
  setTimeout(() => {
    if (link.parentNode) link.parentNode.removeChild(link);
    URL.revokeObjectURL(url);
  }, 1500);
};

const formatPaceStatusLabel = (audit) => {
  const isFast = Boolean(audit?.exit3Yr?.fastTrackEligible || audit?.exit4Yr?.fastTrackEligible);
  const isSlow = Boolean(audit?.exit3Yr?.slowPaceMode || audit?.exit4Yr?.slowPaceMode);
  if (isFast && isSlow) return 'Fast-Track / Slow-Pace';
  if (isFast) return 'Fast-Track (N-1)';
  if (isSlow) return 'Slow-Pace (N+2)';
  return 'Standard';
};

const buildAggregateRowsForStudents = (
  students = [],
  { collegeMap = null, subjectMap = null, rulesConfig = null, prnPermissionsMap = null, auditMap = null } = {}
) => {
  const activeCfg = rulesConfig || getActiveFyugpRulesConfig();
  const collegeBuckets = new Map();
  const subjectBuckets = new Map();
  const streamCounts = new Map();
  for (const s of (activeCfg?.streams || [])) {
    if (s?.id && s.enabled !== false) streamCounts.set(s.id, 0);
  }
  streamCounts.set('Other', 0);

  const ensureCollege = (code, name) => {
    const key = code || 'UNKNOWN';
    if (!collegeBuckets.has(key)) {
      collegeBuckets.set(key, {
        code: key,
        name: name || (key === 'UNKNOWN' ? 'Unknown / Missing Seat Code' : key),
        students: 0,
        streamCounts: new Map(),
        exit3Eligible: 0,
        exit3Deficit: 0,
        honoursEligible: 0,
        researchEligible: 0,
        exit4Eligible: 0,
        missingMandatory: 0,
        missingIntern: 0,
        foundationDeficit: 0,
        absentOrFailed: 0,
        restrictionFlagged: 0,
        blocksExit: 0,
        restrictionPermitted: 0,
        collegeTransfers: 0,
        programmeChanges: 0,
        pctSum: 0,
        pctCount: 0
      });
    }
    return collegeBuckets.get(key);
  };

  const ensureSubject = (code, label) => {
    const key = code && code !== '-' ? code : 'UNDECLARED';
    if (!subjectBuckets.has(key)) {
      subjectBuckets.set(key, {
        code: key,
        label: label && label !== '-' ? label : 'Undeclared / Foundation Only',
        students: 0,
        singleMajor: 0,
        majorWithMinor: 0,
        majorWithVocationalMinor: 0,
        majorMultiDisc: 0,
        doubleMajor: 0,
        multidisciplinary: 0,
        exit3Eligible: 0,
        honoursEligible: 0,
        researchEligible: 0,
        restrictionFlagged: 0,
        creditsSum: 0,
        pctSum: 0,
        pctCount: 0
      });
    }
    return subjectBuckets.get(key);
  };

  for (let i = 0; i < students.length; i++) {
    const st = students[i];
    const audit =
      (auditMap && auditMap.get(st.studentKey)) ||
      evaluateStudentFyugpEligibility(st, subjectMap, collegeMap, activeCfg, prnPermissionsMap);
    const tInfo = audit.transferInfo || {};
    const aRules = audit.appliedRules || activeCfg?.baseRules || {};
    const tagKey = streamCounts.has(audit.programmeTag) ? audit.programmeTag : 'Other';
    streamCounts.set(tagKey, (streamCounts.get(tagKey) || 0) + 1);

    const col = ensureCollege(tInfo.currentCollegeCode, tInfo.currentCollegeName);
    col.students += 1;
    col.streamCounts.set(tagKey, (col.streamCounts.get(tagKey) || 0) + 1);
    if (audit.exit3Yr?.eligible) col.exit3Eligible += 1;
    else col.exit3Deficit += 1;
    if (audit.honoursEntry?.eligible) col.honoursEligible += 1;
    if (audit.honoursResearchEntry?.eligible) col.researchEligible += 1;
    if (audit.exit4Yr?.eligible) col.exit4Eligible += 1;
    if (audit.allMandatory3YrMet === false) col.missingMandatory += 1;
    if (aRules.INTERNSHIP_REQUIRED !== false && audit.internshipCredits < aRules.INTERNSHIP_CREDITS) col.missingIntern += 1;
    if (audit.foundationTotal < aRules.FOUNDATION_TOTAL_CREDITS) col.foundationDeficit += 1;
    if ((audit.absentOrFailedCount || 0) > 0) col.absentOrFailed += 1;
    if (audit.courseRestrictions?.hasUnpermittedViolation) col.restrictionFlagged += 1;
    else if (audit.courseRestrictions?.hasPermittedExemption) col.restrictionPermitted += 1;
    if (audit.courseRestrictions?.blocksExitViolation) col.blocksExit += 1;
    if (tInfo.hasCollegeTransfer) col.collegeTransfers += 1;
    if (tInfo.hasProgrammeChange) col.programmeChanges += 1;
    if (typeof audit.cumulativePercent === 'number' && Number.isFinite(audit.cumulativePercent)) {
      col.pctSum += audit.cumulativePercent;
      col.pctCount += 1;
    }

    const subj = ensureSubject(audit.majorA?.subjectCode, audit.majorA?.subjectLabel);
    subj.students += 1;
    if (audit.currentPathwayKey === 'singleMajor' || audit.pathways?.singleMajor?.met) subj.singleMajor += 1;
    if (audit.currentPathwayKey === 'majorWithMinor' || audit.pathways?.majorWithMinor?.met) subj.majorWithMinor += 1;
    if (audit.currentPathwayKey === 'majorWithVocationalMinor' || audit.pathways?.majorWithVocationalMinor?.met) subj.majorWithVocationalMinor += 1;
    if (audit.currentPathwayKey === 'majorWithMultipleDisciplines' || audit.pathways?.majorWithMultipleDisciplines?.met) subj.majorMultiDisc += 1;
    if (audit.currentPathwayKey === 'doubleMajor' || audit.isDoubleMajor) subj.doubleMajor += 1;
    if (audit.currentPathwayKey === 'multidisciplinary' || audit.pathways?.multidisciplinary?.met) subj.multidisciplinary += 1;
    if (audit.exit3Yr?.eligible) subj.exit3Eligible += 1;
    if (audit.honoursEntry?.eligible) subj.honoursEligible += 1;
    if (audit.honoursResearchEntry?.eligible) subj.researchEligible += 1;
    if (audit.courseRestrictions?.hasUnpermittedViolation) subj.restrictionFlagged += 1;
    subj.creditsSum += Number(audit.totalCredits || 0);
    if (typeof audit.cumulativePercent === 'number' && Number.isFinite(audit.cumulativePercent)) {
      subj.pctSum += audit.cumulativePercent;
      subj.pctCount += 1;
    }
  }

  const streamKeys = Array.from(streamCounts.keys());
  const collegeRows = Array.from(collegeBuckets.values())
    .sort((a, b) => b.students - a.students || a.code.localeCompare(b.code))
    .map((c, idx) => {
      const row = {
        'Sl No': idx + 1,
        'College Code': c.code,
        'College Name': c.name,
        'Total Students': c.students
      };
      for (const sk of streamKeys) {
        row[`${sk} Students`] = c.streamCounts.get(sk) || 0;
      }
      row['3-Yr Exit Eligible'] = c.exit3Eligible;
      row['3-Yr Exit Deficit'] = c.exit3Deficit;
      row['4-Yr Honours Eligible'] = c.honoursEligible;
      row['Research Eligible (≥75%)'] = c.researchEligible;
      row['4-Yr Exit Eligible'] = c.exit4Eligible;
      row['Missing Mandatory / KKS'] = c.missingMandatory;
      row['Missing Internship'] = c.missingIntern;
      row['Foundation Deficit'] = c.foundationDeficit;
      row['Absent / Fail Students'] = c.absentOrFailed;
      row['Restriction Flagged'] = c.restrictionFlagged;
      row['Blocks Exit Violations'] = c.blocksExit;
      row['University Permitted (PRN)'] = c.restrictionPermitted;
      row['College Transfers'] = c.collegeTransfers;
      row['Programme Changes'] = c.programmeChanges;
      row['Avg Sem 1-6 %'] = c.pctCount > 0 ? Number((c.pctSum / c.pctCount).toFixed(2)) : 'N/A';
      return row;
    });

  const subjectRows = Array.from(subjectBuckets.values())
    .sort((a, b) => b.students - a.students || a.code.localeCompare(b.code))
    .map((s, idx) => ({
      'Sl No': idx + 1,
      'Subject Code': s.code,
      'Major Subject': s.label,
      'Total Students': s.students,
      'Single Major': s.singleMajor,
      'Major w/ Minor': s.majorWithMinor,
      'Major w/ Voc. Minor': s.majorWithVocationalMinor,
      'Major + 2 Disc.': s.majorMultiDisc,
      'Double Major': s.doubleMajor,
      'Multidisciplinary': s.multidisciplinary,
      '3-Yr Exit Eligible': s.exit3Eligible,
      '4-Yr Honours Eligible': s.honoursEligible,
      'Research Eligible': s.researchEligible,
      'Restriction Flagged': s.restrictionFlagged,
      'Avg Total Credits': s.students > 0 ? Number((s.creditsSum / s.students).toFixed(2)) : 0,
      'Avg Sem 1-6 %': s.pctCount > 0 ? Number((s.pctSum / s.pctCount).toFixed(2)) : 'N/A'
    }));

  return { collegeRows, subjectRows, streamCounts };
};

export const buildAggregatedStudentWorkbook = (
  students = [],
  rawEntries = [],
  {
    includeFyugpAudit = false,
    collegeMap = null,
    subjectMap = null,
    rulesConfig = null,
    prnPermissionsMap = null,
    auditMap = null,
    maxRawDetailRows = DEFAULT_MAX_RAW_DETAIL_ROWS
  } = {}
) => {
  const wb = XLSX.utils.book_new();
  const activeCfg = rulesConfig || getActiveFyugpRulesConfig();

  // Sheet 1: One row per student (PRN + Seat Number) with all selected courses across uploaded programme terms
  const summaryRows = sanitizeSheetRows(
    students.map((st, idx) => {
      const stream = detectStudentProgrammeStream(st.programTerms, activeCfg);
      return {
        'Sl No': idx + 1,
        PRN: st.prn,
        'Seat Number': (st.seatNumbers || []).join(', ') || st.seatNumber,
        'Programme Stream': stream.primaryTag,
        Faculty: (st.faculties || []).join(' | '),
        'Programme Terms Count': st.totalTerms,
        'Unique Courses Count': st.totalCourses,
        'Total Assessment Entries': st.totalEntries,
        'Programme Terms': (st.programTerms || []).join(' | '),
        'All Selected Courses (Term-Wise)': (st.termsBreakdown || [])
          .map(
            (tb) =>
              `[${tb.semesterBadge}] ${(tb.courses || []).map((c) => `${c.courseCode}${c.courseName ? ` - ${c.courseName}` : ''}`).join(', ')}`
          )
          .join(' || '),
        'All Course Codes': (st.courses || []).map((c) => c.courseCode).filter(Boolean).join(', ')
      };
    })
  );

  const summaryWs = XLSX.utils.json_to_sheet(
    summaryRows.length > 0
      ? summaryRows
      : [
          {
            'Sl No': '',
            PRN: '',
            'Seat Number': '',
            'Programme Stream': '',
            Faculty: '',
            'Programme Terms Count': '',
            'Unique Courses Count': '',
            'Total Assessment Entries': '',
            'Programme Terms': '',
            'All Selected Courses (Term-Wise)': '',
            'All Course Codes': ''
          }
        ]
  );
  summaryWs['!cols'] = [
    { wch: 7 }, { wch: 20 }, { wch: 16 }, { wch: 16 }, { wch: 24 }, { wch: 14 },
    { wch: 14 }, { wch: 14 }, { wch: 46 }, { wch: 75 }, { wch: 36 }
  ];
  forceTextColumnsOnSheet(summaryWs, [1, 2, 10]);
  XLSX.utils.book_append_sheet(wb, summaryWs, 'Student_Courses_Summary');

  // Sheet 2: Term-wise Student Courses (1 row per Student x Programme Term)
  const termRows = [];
  for (const st of students) {
    for (const tb of (st.termsBreakdown || [])) {
      termRows.push({
        PRN: st.prn,
        'Seat Number': (tb.seatNumbers && tb.seatNumbers.join(', ')) || (st.seatNumbers || []).join(', ') || st.seatNumber,
        Faculty: (tb.faculties && tb.faculties.join(' | ')) || (st.faculties || []).join(' | '),
        'Program Term Name': tb.programTermName,
        'Term Badge': tb.semesterBadge,
        'Courses in Term': (tb.courses || []).length,
        'Course Codes': (tb.courses || []).map((c) => c.courseCode).filter(Boolean).join(', '),
        'Selected Courses & Marks': (tb.courses || [])
          .map(
            (c) =>
              `${c.courseCode}${c.courseName ? ` (${c.courseName})` : ''}${c.marksSummary ? ` [${c.marksSummary}]` : ''}`
          )
          .join(' | ')
      });
    }
  }
  const safeTermRows = sanitizeSheetRows(termRows);
  const termWs = XLSX.utils.json_to_sheet(
    safeTermRows.length > 0
      ? safeTermRows
      : [
          {
            PRN: '',
            'Seat Number': '',
            Faculty: '',
            'Program Term Name': '',
            'Term Badge': '',
            'Courses in Term': '',
            'Course Codes': '',
            'Selected Courses & Marks': ''
          }
        ]
  );
  termWs['!cols'] = [
    { wch: 20 }, { wch: 16 }, { wch: 24 }, { wch: 48 },
    { wch: 18 }, { wch: 14 }, { wch: 34 }, { wch: 75 }
  ];
  forceTextColumnsOnSheet(termWs, [0, 1, 6]);
  XLSX.utils.book_append_sheet(wb, termWs, 'Term_Wise_Breakdown');

  // Sheet 3: Full deduplicated source entries (capped to prevent browser OOM / Excel 1,048,576 row limit crash)
  const rawList = Array.isArray(rawEntries) ? rawEntries : [];
  const rawCap = Number.isFinite(maxRawDetailRows) && maxRawDetailRows >= 0 ? maxRawDetailRows : DEFAULT_MAX_RAW_DETAIL_ROWS;
  if (rawList.length <= rawCap) {
    const detailRows = sanitizeSheetRows(
      rawList.map((e) => ({
        Faculty: e.faculty,
        'Program Term Name': e.programTermName,
        'Bundle Number': e.bundleNumber,
        'Course Code': e.courseCode,
        'Course Name': e.courseName,
        Section: e.section,
        'Seat Number': e.seatNumber,
        Marks: e.marks,
        Remark: e.remark,
        PRN: e.prn,
        'AM Max Marks': e.amMaxMarks,
        'AT Max Marks': e.atMaxMarks,
        'Teaching Learning Method': e.teachingLearningMethod,
        'Assessment Type': e.assessmentType,
        'Assessment Method': e.assessmentMethod,
        'User Name': e.userName,
        'Imported on': e.importedOn,
        'User type ( examiner/moderator/evaluator)': e.userType,
        'Import type ( modified / imported)': e.importType,
        'ADEC Name': e.adecName,
        'Source File': e.sourceFile
      }))
    );

    const detailWs = XLSX.utils.json_to_sheet(detailRows);
    detailWs['!cols'] = [
      { wch: 22 }, { wch: 44 }, { wch: 14 }, { wch: 16 }, { wch: 34 },
      { wch: 10 }, { wch: 14 }, { wch: 10 }, { wch: 14 }, { wch: 20 },
      { wch: 13 }, { wch: 13 }, { wch: 20 }, { wch: 16 }, { wch: 16 },
      { wch: 22 }, { wch: 18 }, { wch: 22 }, { wch: 20 }, { wch: 22 }, { wch: 26 }
    ];
    forceTextColumnsOnSheet(detailWs, [2, 3, 6, 9]);
    XLSX.utils.book_append_sheet(wb, detailWs, 'Full_Consolidated_Records');
  } else {
    const noticeWs = XLSX.utils.aoa_to_sheet([
      ['Raw Records Sheet Omitted (Excel Row/Memory Protection)'],
      ['Total Scoped Raw Entries', rawList.length],
      ['Browser Single-Sheet Export Cap', rawCap],
      ['Note', 'Excel supports max 1,048,576 rows per sheet and browsers can run out of memory exporting huge raw sheets.'],
      ['What IS Included', 'Student_Courses_Summary, Term_Wise_Breakdown, and FYUGP_Eligibility_Audit contain ALL matching students in full.'],
      ['Tip', 'Filter by Semester, Sheet, College, or select specific students to export Full_Consolidated_Records.']
    ]);
    noticeWs['!cols'] = [{ wch: 36 }, { wch: 82 }];
    XLSX.utils.book_append_sheet(wb, noticeWs, 'Raw_Records_Notice');
  }

  if (includeFyugpAudit) {
    const baseR = activeCfg?.baseRules || {};
    const auditRows = sanitizeSheetRows(
      students.map((st, idx) => {
        const audit =
          (auditMap && auditMap.get(st.studentKey)) ||
          evaluateStudentFyugpEligibility(st, subjectMap, collegeMap, activeCfg, prnPermissionsMap);
        const tInfo = audit.transferInfo || {};
        const aRules = audit.standardRules || baseR;
        const dynCols = buildDynamicFoundationAndMandatoryCols(audit, activeCfg);
        const restrictionCols = buildRestrictionExportCols(audit);
        const honoursColLabel = `4-Yr Honours Entry (${aRules.HONOURS_RULE_LABEL === 'Clause 10.3.1' ? 'Cl. 10.3.1' : (aRules.HONOURS_RULE_LABEL || 'Cl. 10.3.1')})`;
        return {
          'Sl No': idx + 1,
          PRN: st.prn,
          'Seat Numbers': (st.seatNumbers || []).join(', ') || st.seatNumber,
          University: audit.universityName || activeCfg?.universityName || '',
          'Programme Stream': audit.programmeTag,
          'College Code': tInfo.currentCollegeCode || '-',
          'College Name': tInfo.currentCollegeName || '-',
          'Seat Programme': tInfo.currentSeatProgrammeLabel || '-',
          'College Transfer': tInfo.hasCollegeTransfer ? 'Yes' : 'No',
          'College Transfer Path': tInfo.collegeTransferPath || '-',
          'Programme Change': tInfo.hasProgrammeChange ? 'Yes' : 'No',
          'Programme Change Path': tInfo.programmeChangePath || '-',
          'Detected Pathway': audit.detectedPathway,
          'Total Credits': audit.totalCredits,
          'Sem 1-6 Credits': audit.sem1to6Credits,
          'Sem 7-8 Credits': audit.sem7to8Credits,
          ...dynCols,
          [`Internship (${aRules.INTERNSHIP_CREDITS})`]: audit.internshipCredits,
          [`Discipline Credits (${aRules.DISCIPLINE_3YR_MIN_CREDITS})`]: audit.totalDisciplineCredits,
          'Major Subject (DSC/DSE)': audit.majorA.subjectLabel,
          'Major Credits': audit.majorACredits,
          'Major L300+ Courses': audit.majorA.level300PlusCount,
          'Minor / Major B Subject': audit.isDoubleMajor
            ? `${audit.majorB.subjectLabel} (Major B)`
            : audit.primaryMinor.subjectLabel,
          'Minor / Major B Credits': audit.isDoubleMajor ? audit.majorBCredits : audit.primaryMinor.credits,
          'Minor 2 Subject': audit.secondaryMinor.subjectLabel,
          'Minor 2 Credits': audit.secondaryMinor.credits,
          'All DSC/DSE Disciplines': audit.disciplines
            .map((d) => `${d.role}: ${d.subjectLabel} (${d.credits} cr, ${d.coursesCount} papers)`)
            .join(' | ') || '-',
          'Sem 1-6 %': audit.cumulativePercent !== null ? audit.cumulativePercent : 'N/A',
          'CGPA (Sem 1-6)': audit.estimatedCgpa !== null ? audit.estimatedCgpa : 'N/A',
          'CGPA Status': audit.estimatedCgpa === null ? 'N/A' : audit.cgpaProvisional ? 'Provisional' : 'Complete',
          'SGPA by Semester': Object.entries(audit.sgpaBySemester).map(([sem, v]) => `S${sem}: ${v}`).join(', ') || '-',
          'Absent/Fail Courses': audit.absentOrFailedCount || 0,
          'Papers Not Passed (Reason)': audit.notPassedCourses.map((c) => `${c.courseCode || c.courseName}: ${c.result.reason}`).join('; ') || '-',
          'Papers Without Complete Result': audit.pendingCourses.length,
          'Pace Status': formatPaceStatusLabel(audit),
          'Underloaded Semesters': Array.isArray(audit.underloadedSemesters) && audit.underloadedSemesters.length > 0
            ? audit.underloadedSemesters.map((u) => (typeof u === 'object' ? `S${u.semester} (${u.credits}cr)` : `S${u}`)).join(', ')
            : '-',
          [`Semesters Over ${aRules.MAX_SEMESTER_CREDITS} Credits`]: audit.overloadedSemesters.map((u) => `S${u.semester} (${u.credits}cr)`).join(', ') || '-',
          'Blocks Exit Violation': audit.courseRestrictions?.blocksExitViolation ? 'Yes' : 'No',
        'Semester Paper Count Check': formatSemesterPaperCheck(audit),
          [`3-Yr UG Exit (${aRules.EXIT_3YR_MIN_CREDITS} cr)`]: audit.exit3Yr.eligible
            ? 'Eligible'
            : audit.exit3Yr.provisional ? 'Provisional (results awaited)' : audit.exit3Yr.exceedsMax
              ? `Exceeds ${aRules.EXIT_3YR_MAX_CREDITS} Max`
              : `Not Yet (${audit.exit3Yr.creditsRemaining} cr short)`,
          [honoursColLabel]: audit.honoursEntry.enabled === false
            ? 'Disabled'
            : audit.honoursEntry.eligible ? 'Eligible' : audit.honoursEntry.provisional ? 'Provisional (results awaited)' : 'Not Eligible',
          'Double Major Note': audit.honoursEntry.clause14_4Note || '-',
          '4-Yr Honours w/ Research': audit.honoursResearchEntry.enabled === false
            ? 'Disabled'
            : audit.honoursResearchEntry.eligible
              ? 'Academic Eligible'
              : audit.honoursResearchEntry.provisional ? 'Provisional (results awaited)' : 'Not Eligible',
          [`4-Yr UG Exit (${aRules.EXIT_4YR_MIN_CREDITS} cr)`]: audit.exit4Yr.enabled === false
            ? 'Disabled'
            : audit.exit4Yr.eligible
              ? 'Eligible'
              : audit.exit4Yr.provisional ? 'Provisional (results awaited)' : audit.exit4Yr.exceedsMax
                ? `Exceeds ${aRules.EXIT_4YR_MAX_CREDITS} Max`
                : `Not Yet (${audit.exit4Yr.creditsRemaining} cr short)`,
          [`Fast-Track (${aRules.FAST_TRACK_SEMESTERS} Sem)`]: audit.exit4Yr.fastTrackEligible ? 'Yes' : 'No',
          'Max Duration Year (3-Yr)': audit.maxCompletionYear3Yr || 'N/A',
          'Max Duration Year': audit.maxCompletionYear || 'N/A',
          'Closest Exit Pathway': audit.exitPlanner?.closestPathway?.label || audit.detectedPathway,
          'Next-Sem Credits Needed (Subject-Wise)': audit.exitPlanner?.recommendedActionLine || '-',
          'Deficits / Remarks':
            audit.exit3Yr.deficits.length > 0
              ? audit.exit3Yr.deficits.join('; ')
              : 'All 3-Yr UG Exit criteria satisfied',
          ...restrictionCols
        };
      })
    );

    const emptyDynCols = buildDynamicFoundationAndMandatoryCols(null, activeCfg);
    const auditWs = XLSX.utils.json_to_sheet(
      auditRows.length > 0
        ? auditRows
        : [
            {
              'Sl No': '',
              PRN: '',
              'Seat Numbers': '',
              University: '',
              'Programme Stream': '',
              'College Code': '',
              'College Name': '',
              'Seat Programme': '',
              'College Transfer': '',
              'College Transfer Path': '',
              'Programme Change': '',
              'Programme Change Path': '',
              'Detected Pathway': '',
              'Total Credits': '',
              'Sem 1-6 Credits': '',
              'Sem 7-8 Credits': '',
              ...emptyDynCols,
              'Deficits / Remarks': ''
            }
          ]
    );
    auditWs['!cols'] = [
      { wch: 7 }, { wch: 20 }, { wch: 22 }, { wch: 22 }, { wch: 15 },
      { wch: 13 }, { wch: 36 }, { wch: 24 }, { wch: 16 }, { wch: 44 }, { wch: 17 }, { wch: 38 },
      { wch: 28 }, { wch: 13 }, { wch: 14 }, { wch: 14 }, { wch: 18 }
    ];
    forceTextColumnsOnSheet(auditWs, [1, 2]);
    XLSX.utils.book_append_sheet(wb, auditWs, 'FYUGP_Eligibility_Audit');
  }

  return wb;
};

/**
 * Builds a fast, targeted 2-sheet (or 4-sheet with includeAggregates=true) Audit Report workbook
 * dynamically adapted to the active University Profile.
 */
export const buildFyugpAuditReportWorkbook = (
  students = [],
  {
    reportTitle = 'FYUGP Eligibility & Pathway Report',
    collegeMap = null,
    subjectMap = null,
    auditMap = null,
    rulesConfig = null,
    prnPermissionsMap = null,
    includeAggregates = false
  } = {}
) => {
  const wb = XLSX.utils.book_new();
  const activeCfg = rulesConfig || getActiveFyugpRulesConfig();
  const streamCounts = new Map();
  for (const s of (activeCfg?.streams || [])) {
    if (s?.id && s.enabled !== false) streamCounts.set(s.id, 0);
  }
  streamCounts.set('Other', 0);
  const pathwayCounts = new Map();
  const collegeSet = new Set();
  let restrictionFlaggedCount = 0;
  let restrictionPermittedCount = 0;
  let blocksExitCount = 0;

  const rows = sanitizeSheetRows(
    students.map((st, idx) => {
      const audit =
        (auditMap && auditMap.get(st.studentKey)) ||
        evaluateStudentFyugpEligibility(st, subjectMap, collegeMap, activeCfg, prnPermissionsMap);
      const tInfo = audit.transferInfo || {};
      const aRules = audit.standardRules || activeCfg?.baseRules || {};
      const dynCols = buildDynamicFoundationAndMandatoryCols(audit, activeCfg, { reportStyle: true });
      const restrictionCols = buildRestrictionExportCols(audit);
      if (audit.courseRestrictions?.hasUnpermittedViolation) restrictionFlaggedCount += 1;
      else if (audit.courseRestrictions?.hasPermittedExemption) restrictionPermittedCount += 1;
      if (audit.courseRestrictions?.blocksExitViolation) blocksExitCount += 1;

      const tagKey = streamCounts.has(audit.programmeTag) ? audit.programmeTag : 'Other';
      streamCounts.set(tagKey, (streamCounts.get(tagKey) || 0) + 1);
      const pwKey = audit.detectedPathway || 'In Progress';
      pathwayCounts.set(pwKey, (pathwayCounts.get(pwKey) || 0) + 1);
      if (tInfo.currentCollegeCode) collegeSet.add(tInfo.currentCollegeCode);

      return {
        'Sl No': idx + 1,
        PRN: st.prn,
        'Seat Numbers': (st.seatNumbers && st.seatNumbers.join(', ')) || st.seatNumber || '',
        University: audit.universityName || activeCfg?.universityName || '',
        'Programme Stream': audit.programmeTag,
        'College Code': tInfo.currentCollegeCode || '-',
        'College Name': tInfo.currentCollegeName || '-',
        'College Transfer': tInfo.hasCollegeTransfer ? 'Yes' : 'No',
        'College Transfer Path': tInfo.collegeTransferPath || '-',
        'Programme Change': tInfo.hasProgrammeChange ? 'Yes' : 'No',
        'Programme Change Path': tInfo.programmeChangePath || '-',
        'Detected Pathway': audit.detectedPathway,
        'Major Subject (DSC/DSE)': audit.majorA.subjectLabel,
        'Major Credits': audit.majorACredits,
        'Major L300+ Courses': audit.majorA.level300PlusCount,
        'Minor / Major B Subject': audit.isDoubleMajor
          ? `${audit.majorB.subjectLabel} (Major B)`
          : audit.primaryMinor.subjectLabel,
        'Minor / Major B Credits': audit.isDoubleMajor ? audit.majorBCredits : audit.primaryMinor.credits,
        'Minor 2 Subject': audit.secondaryMinor.subjectLabel,
        'Total Credits': audit.totalCredits,
        'Sem 1-6 Credits': audit.sem1to6Credits,
        'Sem 7-8 Credits': audit.sem7to8Credits,
        ...dynCols,
        [`Internship (${aRules.INTERNSHIP_CREDITS})`]: audit.internshipCredits,
        [`Discipline (${aRules.DISCIPLINE_3YR_MIN_CREDITS})`]: audit.totalDisciplineCredits,
        'Sem 1-6 %': audit.cumulativePercent !== null ? audit.cumulativePercent : 'N/A',
        'CGPA (Sem 1-6)': audit.estimatedCgpa !== null ? audit.estimatedCgpa : 'N/A',
        'CGPA Status': audit.estimatedCgpa === null ? 'N/A' : audit.cgpaProvisional ? 'Provisional' : 'Complete',
        'SGPA by Semester': Object.entries(audit.sgpaBySemester).map(([sem, v]) => `S${sem}: ${v}`).join(', ') || '-',
        'Absent/Fail Courses': audit.absentOrFailedCount || 0,
        'Papers Not Passed (Reason)': audit.notPassedCourses.map((c) => `${c.courseCode || c.courseName}: ${c.result.reason}`).join('; ') || '-',
        'Papers Without Complete Result': audit.pendingCourses.length,
        'Pace Status': formatPaceStatusLabel(audit),
        'Underloaded Semesters': Array.isArray(audit.underloadedSemesters) && audit.underloadedSemesters.length > 0
          ? audit.underloadedSemesters.map((u) => (typeof u === 'object' ? `S${u.semester} (${u.credits}cr)` : `S${u}`)).join(', ')
          : '-',
        [`Semesters Over ${aRules.MAX_SEMESTER_CREDITS} Credits`]: audit.overloadedSemesters.map((u) => `S${u.semester} (${u.credits}cr)`).join(', ') || '-',
        'Blocks Exit Violation': audit.courseRestrictions?.blocksExitViolation ? 'Yes' : 'No',
        'Semester Paper Count Check': formatSemesterPaperCheck(audit),
        [`3-Yr UG Exit (${aRules.EXIT_3YR_MIN_CREDITS} cr)`]: audit.exit3Yr.eligible
          ? 'Eligible'
          : audit.exit3Yr.provisional ? 'Provisional (results awaited)' : audit.exit3Yr.exceedsMax
            ? `Exceeds ${aRules.EXIT_3YR_MAX_CREDITS} Max`
            : `Not Yet (${audit.exit3Yr.creditsRemaining} cr short)`,
        '4-Yr Honours Entry': audit.honoursEntry.enabled === false
          ? 'Disabled'
          : audit.honoursEntry.eligible ? 'Eligible' : audit.honoursEntry.provisional ? 'Provisional (results awaited)' : 'Not Eligible',
        'Double Major Note': audit.honoursEntry.clause14_4Note || '-',
        'Honours w/ Research': audit.honoursResearchEntry.enabled === false
          ? 'Disabled'
          : audit.honoursResearchEntry.eligible
            ? 'Academic Eligible'
            : audit.honoursResearchEntry.provisional ? 'Provisional (results awaited)' : 'Not Eligible',
        [`4-Yr UG Exit (${aRules.EXIT_4YR_MIN_CREDITS} cr)`]: audit.exit4Yr.enabled === false
          ? 'Disabled'
          : audit.exit4Yr.eligible
            ? 'Eligible'
            : audit.exit4Yr.provisional ? 'Provisional (results awaited)' : audit.exit4Yr.exceedsMax
              ? `Exceeds ${aRules.EXIT_4YR_MAX_CREDITS} Max`
              : `Not Yet (${audit.exit4Yr.creditsRemaining} cr short)`,
        'Closest Exit Pathway': audit.exitPlanner?.closestPathway?.label || audit.detectedPathway,
        'Next-Sem Credits Needed (Subject-Wise)': audit.exitPlanner?.recommendedActionLine || '-',
        'Deficits / Remarks':
          audit.exit3Yr.deficits.length > 0
            ? audit.exit3Yr.deficits.join('; ')
            : 'All 3-Yr UG Exit criteria satisfied',
        ...restrictionCols
      };
    })
  );

  // Sheet 1: Report Summary
  const summaryAoa = [
    [safeExcelCell(reportTitle)],
    ['University Profile', safeExcelCell(`${activeCfg?.universityName || 'Default'} — ${activeCfg?.schemeName || ''}`.trim())],
    ['Generated On', new Date().toLocaleString()],
    ['Total Students in Report', students.length],
    ['Distinct Colleges Represented', collegeSet.size],
    ['Restriction Flagged (No Permission)', restrictionFlaggedCount],
    ['Blocks Exit Violations', blocksExitCount],
    ['University Permitted (PRN Flagged)', restrictionPermittedCount],
    [],
    ['Programme Stream Breakdown', 'Students'],
    ...Array.from(streamCounts.entries()),
    [],
    ['Pathway Breakdown', 'Students'],
    ...Array.from(pathwayCounts.entries())
      .sort((a, b) => b[1] - a[1])
      .map(([pw, cnt]) => [safeExcelCell(pw), cnt])
  ];
  const summaryWs = XLSX.utils.aoa_to_sheet(summaryAoa);
  summaryWs['!cols'] = [{ wch: 42 }, { wch: 28 }];
  XLSX.utils.book_append_sheet(wb, summaryWs, 'Report_Summary');

  // Sheet 2: Students Audit List
  const listWs = XLSX.utils.json_to_sheet(
    rows.length > 0
      ? rows
      : [{ 'Sl No': '', PRN: '', 'Seat Numbers': '', University: '', 'Programme Stream': '', 'Deficits / Remarks': 'No matching students' }]
  );
  listWs['!cols'] = [
    { wch: 7 }, { wch: 20 }, { wch: 22 }, { wch: 22 }, { wch: 15 },
    { wch: 13 }, { wch: 34 }, { wch: 15 }, { wch: 42 }, { wch: 16 }, { wch: 36 },
    { wch: 28 }, { wch: 26 }, { wch: 13 }, { wch: 16 }, { wch: 26 }, { wch: 17 }, { wch: 22 }
  ];
  forceTextColumnsOnSheet(listWs, [1, 2]);
  XLSX.utils.book_append_sheet(wb, listWs, 'Students_Audit_List');

  if (includeAggregates) {
    const { collegeRows, subjectRows } = buildAggregateRowsForStudents(students, {
      collegeMap, subjectMap, rulesConfig: activeCfg, prnPermissionsMap, auditMap
    });
    const collegeWs = XLSX.utils.json_to_sheet(
      collegeRows.length > 0
        ? sanitizeSheetRows(collegeRows)
        : [{ 'College Code': '', 'College Name': 'No college records' }]
    );
    collegeWs['!cols'] = [{ wch: 7 }, { wch: 13 }, { wch: 40 }, { wch: 14 }];
    XLSX.utils.book_append_sheet(wb, collegeWs, 'College_Wise_Summary');

    const subjectWs = XLSX.utils.json_to_sheet(
      subjectRows.length > 0
        ? sanitizeSheetRows(subjectRows)
        : [{ 'Subject Code': '', 'Major Subject': 'No major subject records' }]
    );
    subjectWs['!cols'] = [{ wch: 7 }, { wch: 13 }, { wch: 34 }, { wch: 14 }];
    XLSX.utils.book_append_sheet(wb, subjectWs, 'Major_Subject_Summary');
  }

  return wb;
};

export const buildFyugpCollegeSummaryWorkbook = (
  students = [],
  { reportTitle = 'College-Wise FYUGP Summary Report', collegeMap = null, subjectMap = null, auditMap = null, rulesConfig = null, prnPermissionsMap = null } = {}
) => {
  const wb = XLSX.utils.book_new();
  const activeCfg = rulesConfig || getActiveFyugpRulesConfig();
  const { collegeRows, streamCounts } = buildAggregateRowsForStudents(students, {
    collegeMap, subjectMap, rulesConfig: activeCfg, prnPermissionsMap, auditMap
  });
  const summaryWs = XLSX.utils.aoa_to_sheet([
    [safeExcelCell(reportTitle)],
    ['University Profile', safeExcelCell(`${activeCfg?.universityName || 'Default'} — ${activeCfg?.schemeName || ''}`.trim())],
    ['Generated On', new Date().toLocaleString()],
    ['Total Students Analyzed', students.length],
    ['Distinct Colleges', collegeRows.length],
    [],
    ['Programme Stream Breakdown', 'Students'],
    ...Array.from(streamCounts.entries())
  ]);
  summaryWs['!cols'] = [{ wch: 36 }, { wch: 30 }];
  XLSX.utils.book_append_sheet(wb, summaryWs, 'Report_Summary');

  const collegeWs = XLSX.utils.json_to_sheet(
    collegeRows.length > 0
      ? sanitizeSheetRows(collegeRows)
      : [{ 'College Code': '', 'College Name': 'No college records' }]
  );
  collegeWs['!cols'] = [
    { wch: 7 }, { wch: 14 }, { wch: 42 }, { wch: 14 }, { wch: 13 }, { wch: 13 }, { wch: 13 }
  ];
  XLSX.utils.book_append_sheet(wb, collegeWs, 'College_Wise_Summary');
  return wb;
};

export const buildFyugpSubjectSummaryWorkbook = (
  students = [],
  { reportTitle = 'Major Subject-Wise FYUGP Summary Report', collegeMap = null, subjectMap = null, auditMap = null, rulesConfig = null, prnPermissionsMap = null } = {}
) => {
  const wb = XLSX.utils.book_new();
  const activeCfg = rulesConfig || getActiveFyugpRulesConfig();
  const { subjectRows, streamCounts } = buildAggregateRowsForStudents(students, {
    collegeMap, subjectMap, rulesConfig: activeCfg, prnPermissionsMap, auditMap
  });
  const summaryWs = XLSX.utils.aoa_to_sheet([
    [safeExcelCell(reportTitle)],
    ['University Profile', safeExcelCell(`${activeCfg?.universityName || 'Default'} — ${activeCfg?.schemeName || ''}`.trim())],
    ['Generated On', new Date().toLocaleString()],
    ['Total Students Analyzed', students.length],
    ['Distinct Major Subjects', subjectRows.length],
    [],
    ['Programme Stream Breakdown', 'Students'],
    ...Array.from(streamCounts.entries())
  ]);
  summaryWs['!cols'] = [{ wch: 36 }, { wch: 30 }];
  XLSX.utils.book_append_sheet(wb, summaryWs, 'Report_Summary');

  const subjectWs = XLSX.utils.json_to_sheet(
    subjectRows.length > 0
      ? sanitizeSheetRows(subjectRows)
      : [{ 'Subject Code': '', 'Major Subject': 'No subject records' }]
  );
  subjectWs['!cols'] = [
    { wch: 7 }, { wch: 14 }, { wch: 36 }, { wch: 14 }, { wch: 13 }, { wch: 14 }
  ];
  XLSX.utils.book_append_sheet(wb, subjectWs, 'Major_Subject_Summary');
  return wb;
};
