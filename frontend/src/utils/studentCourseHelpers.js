import * as XLSX from 'xlsx';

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

export const normalizeStudentCourseEntry = (raw = {}, sourceFileOverride = '') => ({
  faculty: cleanStudentField(raw.faculty ?? raw.Faculty),
  programTermName: cleanStudentField(raw.programTermName ?? raw.program_term_name ?? raw['Program Term Name']),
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
  programTermName: ['programtermname', 'programmetermname', 'termname', 'programterm'],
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

  if (bestHeaderIdx === -1 || !bestColMap || bestScore < 3) {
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
    : XLSX.utils.sheet_to_json(XLSX.read(rawText, { type: 'string' }).Sheets.Sheet1 || {}, {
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

export const buildAggregatedStudentWorkbook = (students = [], rawEntries = []) => {
  const wb = XLSX.utils.book_new();

  // Sheet 1: One row per student (PRN + Seat Number) with all selected courses across uploaded programme terms
  const summaryRows = students.map((st, idx) => ({
    'Sl No': idx + 1,
    PRN: st.prn,
    'Seat Number': st.seatNumbers.join(', ') || st.seatNumber,
    Faculty: st.faculties.join(' | '),
    'Programme Terms Count': st.totalTerms,
    'Unique Courses Count': st.totalCourses,
    'Total Assessment Entries': st.totalEntries,
    'Programme Terms': st.programTerms.join(' | '),
    'All Selected Courses (Term-Wise)': st.termsBreakdown
      .map(
        (tb) =>
          `[${tb.semesterBadge}] ${tb.courses.map((c) => `${c.courseCode}${c.courseName ? ` - ${c.courseName}` : ''}`).join(', ')}`
      )
      .join(' || '),
    'All Course Codes': st.courses.map((c) => c.courseCode).filter(Boolean).join(', ')
  }));

  const summaryWs = XLSX.utils.json_to_sheet(
    summaryRows.length > 0
      ? summaryRows
      : [
          {
            'Sl No': '',
            PRN: '',
            'Seat Number': '',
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
    { wch: 7 }, { wch: 20 }, { wch: 16 }, { wch: 24 }, { wch: 14 },
    { wch: 14 }, { wch: 14 }, { wch: 46 }, { wch: 75 }, { wch: 36 }
  ];
  forceTextColumnsOnSheet(summaryWs, [1, 2, 9]);
  XLSX.utils.book_append_sheet(wb, summaryWs, 'Student_Courses_Summary');

  // Sheet 2: Term-wise Student Courses (1 row per Student x Programme Term)
  const termRows = [];
  for (const st of students) {
    for (const tb of st.termsBreakdown) {
      termRows.push({
        PRN: st.prn,
        'Seat Number': (tb.seatNumbers && tb.seatNumbers.join(', ')) || st.seatNumbers.join(', ') || st.seatNumber,
        Faculty: (tb.faculties && tb.faculties.join(' | ')) || st.faculties.join(' | '),
        'Program Term Name': tb.programTermName,
        'Term Badge': tb.semesterBadge,
        'Courses in Term': tb.courses.length,
        'Course Codes': tb.courses.map((c) => c.courseCode).filter(Boolean).join(', '),
        'Selected Courses & Marks': tb.courses
          .map(
            (c) =>
              `${c.courseCode}${c.courseName ? ` (${c.courseName})` : ''}${c.marksSummary ? ` [${c.marksSummary}]` : ''}`
          )
          .join(' | ')
      });
    }
  }
  const termWs = XLSX.utils.json_to_sheet(
    termRows.length > 0
      ? termRows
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

  // Sheet 3: Full deduplicated source entries
  const detailRows = rawEntries.map((e) => ({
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
  }));

  const detailWs = XLSX.utils.json_to_sheet(detailRows);
  detailWs['!cols'] = [
    { wch: 22 }, { wch: 44 }, { wch: 14 }, { wch: 16 }, { wch: 34 },
    { wch: 10 }, { wch: 14 }, { wch: 10 }, { wch: 14 }, { wch: 20 },
    { wch: 13 }, { wch: 13 }, { wch: 20 }, { wch: 16 }, { wch: 16 },
    { wch: 22 }, { wch: 18 }, { wch: 22 }, { wch: 20 }, { wch: 22 }, { wch: 26 }
  ];
  forceTextColumnsOnSheet(detailWs, [2, 3, 6, 9]);
  XLSX.utils.book_append_sheet(wb, detailWs, 'Full_Consolidated_Records');

  return wb;
};
