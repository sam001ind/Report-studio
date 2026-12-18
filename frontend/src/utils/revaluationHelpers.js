import { DEFAULT_USER_DETAILS } from '../data/userDetailsData.js';

/**
 * Normalizes keys for header matching by lowercasing and removing spaces, underscores, and hyphens.
 */
const normalizeHeaderToken = (str) => String(str || '').toLowerCase().replace(/[\s_-]/g, '');

/**
 * Normalizes a PRN / Register No string for matching (trimmed, lowercase, removes .0 float artifacts).
 */
export const normalizePrn = (val) => {
  if (val === null || val === undefined) return '';
  let s = String(val).trim();
  if (/^\d+\.0+$/.test(s)) s = s.replace(/\.0+$/, '');
  return s.toLowerCase();
};

/**
 * Normalizes a Course / Subject Code for matching.
 * Handles formats like "(KU2DSCENG201) English" and trailing punctuation like "KU3DSCCOM203.".
 */
export const normalizeCourseCode = (val) => {
  if (val === null || val === undefined) return '';
  let s = String(val).trim();
  const parenMatch = s.match(/^\(([^)]+)\)/);
  if (parenMatch && parenMatch[1]) {
    s = parenMatch[1].trim();
  }
  return s.replace(/^[\s.:,;]+|[\s.:,;]+$/g, '').toLowerCase();
};

/**
 * Normalizes a Student Name for fallback matching (removes dots/extra spaces, lowercases).
 */
export const normalizePersonName = (val) => {
  if (val === null || val === undefined) return '';
  return String(val).replace(/[.\s]+/g, ' ').trim().toLowerCase();
};

/**
 * Strips leading/trailing whitespace from object keys across all rows.
 */
export const cleanRowKeys = (rows = []) =>
  (rows || []).map((row) => {
    const out = {};
    if (!row || typeof row !== 'object') return out;
    Object.keys(row).forEach((key) => {
      out[key.trim()] = row[key];
    });
    return out;
  });

/**
 * Locates a column key dynamically across the first few rows, supporting exact normalized
 * matches first and substring matches as fallback.
 */
export const findRowKey = (rowsOrRow, possibleNames = [], options = {}) => {
  const { allowSubstring = true } = options;
  const sampleRows = Array.isArray(rowsOrRow) ? rowsOrRow.slice(0, 10) : [rowsOrRow];
  const allKeys = [];
  const seen = new Set();

  sampleRows.forEach((r) => {
    if (!r || typeof r !== 'object') return;
    Object.keys(r).forEach((k) => {
      if (!seen.has(k)) {
        seen.add(k);
        allKeys.push(k);
      }
    });
  });

  if (allKeys.length === 0) return null;

  for (const name of possibleNames) {
    const target = normalizeHeaderToken(name);
    const found = allKeys.find((k) => normalizeHeaderToken(k) === target);
    if (found) return found;
  }
  if (allowSubstring) {
    for (const name of possibleNames) {
      const targetLower = String(name).toLowerCase();
      const found = allKeys.find((k) => k.toLowerCase().includes(targetLower));
      if (found) return found;
    }
  }
  return null;
};

/**
 * Result Sheet filter condition for Odd Semester Valuation: requires TH + ESE assessment component.
 */
export const matchesOddResultCondition = (row) => {
  if (!row || typeof row !== 'object') return false;
  const keys = Object.keys(row);
  const assessmentKeys = keys.filter((k) => k.toLowerCase().includes('assessment'));

  let hasTH = false;
  let hasESE = false;

  for (const k of assessmentKeys) {
    const val = String(row[k] ?? '').trim().toUpperCase();
    if (k.toLowerCase().includes('type')) {
      if (val === 'TH') hasTH = true;
    } else if (k.toLowerCase().includes('method')) {
      if (val === 'ESE') hasESE = true;
    } else {
      if (val === 'TH') hasTH = true;
      if (val === 'ESE') hasESE = true;
    }
  }

  if (!hasTH || !hasESE) {
    for (const k of keys) {
      const val = String(row[k] ?? '').trim().toUpperCase();
      if (val === 'TH') hasTH = true;
      if (val === 'ESE') hasESE = true;
    }
  }

  return hasTH && hasESE;
};

/**
 * For Even Semester Camp Reports: keeps rows unless explicit assessment columns exclude non-TH/ESE rows
 * (most Camp Reports don't have Assessment Type/Method columns at all, so they pass directly).
 */
export const matchesCampRowCondition = (row, hasExplicitAssessmentCols) => {
  if (!hasExplicitAssessmentCols) return true;
  return matchesOddResultCondition(row);
};

/**
 * Filters stacked Application rows for Paid Transaction Status.
 */
export const filterPaidApplicationRows = (rows = []) => {
  if (!rows || rows.length === 0) return [];
  const statusKey = findRowKey(rows, ['TransactionStatus', 'Transaction Status', 'PaymentStatus', 'Payment Status']);
  if (statusKey) {
    return rows.filter((row) => String(row[statusKey] ?? '').trim().toLowerCase() === 'paid');
  }
  return rows.filter((row) =>
    Object.values(row).some((val) => String(val ?? '').trim().toLowerCase() === 'paid')
  );
};

const PRN_ALIASES = [
  'PRN number',
  'PRN',
  'PRNNo',
  'PRN No',
  'Register No',
  'Register Number',
  'Reg No',
  'RegNo',
  'Candidate Code',
  'Student ID'
];

const COURSE_CODE_ALIASES = [
  'course code',
  'course_code',
  'Course Code',
  'A_Course Code',
  'B_Course Code',
  'Course Cod',
  'CourseCode',
  'Subject Code',
  'SubjectCode',
  'Paper Code',
  'PaperCode',
  'QP Code',
  'QPCode'
];

const SEAT_ALIASES = [
  'A_Seat Number',
  'Seat Number',
  'SeatNo',
  'Seat No',
  'Hall Ticket No',
  'Exam Seat No',
  'Register No',
  'Register Number',
  'Reg No',
  'RegNo'
];

const SPECIFIC_NAME_ALIASES = ['A_Student Name', 'Student Name', 'Candidate Name', 'Full Name'];
const EXACT_NAME_ALIASES = ['NAME', 'Name'];

const findStudentNameKey = (rows) =>
  findRowKey(rows, SPECIFIC_NAME_ALIASES) || findRowKey(rows, EXACT_NAME_ALIASES, { allowSubstring: false });

/**
 * Normalizes a Faculty Index / B_Faculty identifier for lookup (strips leading "ID ", spaces, punctuation, lowercases).
 */
export const normalizeFacultyIndex = (val) => {
  if (val === null || val === undefined) return '';
  return String(val).replace(/^id\s+/i, '').toLowerCase().replace(/[^a-z0-9]/g, '');
};

/**
 * Builds an O(1) lookup Map from normalized Faculty Index -> User Details record.
 */
export const buildFacultyIndexLookup = (userDetails = []) => {
  const map = new Map();
  for (let i = 0; i < (userDetails || []).length; i++) {
    const u = userDetails[i];
    if (!u) continue;
    const norm = normalizeFacultyIndex(u.facultyIndex);
    if (norm && !map.has(norm)) {
      map.set(norm, {
        collegeCode: String(u.collegeCode ?? '').trim(),
        collegeName: String(u.collegeName ?? '').trim(),
        collegeDistrict: String(u.collegeDistrict ?? '').trim(),
        name: String(u.name ?? '').trim(),
        mobile: String(u.mobile ?? '').trim(),
        email: String(u.email ?? '').trim(),
        facultyIndex: String(u.facultyIndex ?? '').trim()
      });
    }
  }
  return map;
};

const MATCH_STATUS_ALIASES = ['Match_Status', 'Match Status', 'MatchStatus'];
const CAMP_FACULTY_ALIASES = ['B_Faculty', 'Faculty Index', 'FacultyIndex', 'Faculty'];

const ADES_SEAT_ALIASES = [
  'Seat Number',
  'SeatNumber',
  'SeatNo',
  'Seat_Number',
  'Seat No',
  'A_Seat Number',
  'RollNo',
  'Roll Number',
  'Hall Ticket No'
];

/**
 * Extracts compact unique { PRN, 'Seat Number' } pairs directly from a 2D sheet matrix (AoA),
 * scanning banner rows up to row 15 without allocating full row objects or overflowing the stack.
 */
export const extractPrnSeatRowsFromAoa = (aoa = []) => {
  if (!Array.isArray(aoa) || aoa.length === 0) return [];

  let headerRowIdx = -1;
  let prnColIdx = -1;
  let seatColIdx = -1;
  const prnTokens = new Set(PRN_ALIASES.map(normalizeHeaderToken));
  const seatTokens = new Set(ADES_SEAT_ALIASES.map(normalizeHeaderToken));

  const scanLimit = Math.min(aoa.length, 30);
  for (let r = 0; r < scanLimit; r++) {
    const row = aoa[r];
    if (!Array.isArray(row)) continue;
    let foundPrn = -1;
    let foundSeat = -1;
    for (let c = 0; c < row.length; c++) {
      const tok = normalizeHeaderToken(row[c]);
      if (!tok) continue;
      if (foundPrn === -1 && prnTokens.has(tok)) foundPrn = c;
      if (foundSeat === -1 && seatTokens.has(tok)) foundSeat = c;
    }
    if (foundPrn !== -1 && foundSeat !== -1) {
      headerRowIdx = r;
      prnColIdx = foundPrn;
      seatColIdx = foundSeat;
      break;
    }
  }

  if (headerRowIdx === -1 || prnColIdx === -1 || seatColIdx === -1) {
    return [];
  }

  const seenPrn = new Set();
  const pairs = [];
  for (let r = headerRowIdx + 1; r < aoa.length; r++) {
    const row = aoa[r];
    if (!Array.isArray(row)) continue;
    const rawPrn = row[prnColIdx];
    const normPrn = normalizePrn(rawPrn);
    if (!normPrn || seenPrn.has(normPrn)) continue;
    const rawSeatVal = row[seatColIdx];
    let seatStr = rawSeatVal === null || rawSeatVal === undefined ? '' : String(rawSeatVal).trim();
    if (/^\d+\.0+$/.test(seatStr)) seatStr = seatStr.replace(/\.0+$/, '');
    if (seatStr) {
      seenPrn.add(normPrn);
      pairs.push({ PRN: String(rawPrn).trim(), 'Seat Number': seatStr });
    }
  }
  return pairs;
};

/**
 * Extracts a PRN -> Seat Number lookup map from ADES Report rows.
 * Preserves canonical Seat Number text while normalizing PRN keys.
 */
export const extractPrnToSeatMap = (adesRows = []) => {
  const cleaned = cleanRowKeys(adesRows);
  if (cleaned.length === 0) return new Map();

  const prnKey = findRowKey(cleaned, PRN_ALIASES);
  const seatKey = findRowKey(cleaned, ADES_SEAT_ALIASES);
  if (!prnKey || !seatKey) {
    throw new Error("Could not locate 'PRN' or 'Seat Number' columns in the uploaded ADES Report.");
  }

  const map = new Map();
  cleaned.forEach((row) => {
    const normPrn = normalizePrn(row[prnKey]);
    if (!normPrn) return;
    let rawSeat = row[seatKey] === null || row[seatKey] === undefined ? '' : String(row[seatKey]).trim();
    if (/^\d+\.0+$/.test(rawSeat)) rawSeat = rawSeat.replace(/\.0+$/, '');
    if (rawSeat && !map.has(normPrn)) {
      map.set(normPrn, rawSeat);
    }
  });
  return map;
};

/**
 * Returns true if the Camp Report row represents an "Exact Match" record.
 */
export const isExactMatchCampRow = (row, matchStatusKey) => {
  if (!matchStatusKey) return true;
  return normalizeHeaderToken(row?.[matchStatusKey]) === 'exactmatch';
};

/**
 * Rebuilds a row placing the extracted "Register number" column immediately after PRN Number.
 */
const insertRegisterNumberAfterPrn = (row, prnKey, registerNumberValue) => {
  const ordered = {};
  let inserted = false;
  Object.keys(row).forEach((k) => {
    if (k === 'Register number') return;
    ordered[k] = row[k];
    if (!inserted && k === prnKey) {
      ordered['Register number'] = registerNumberValue;
      inserted = true;
    }
  });
  if (!inserted) {
    ordered['Register number'] = registerNumberValue;
  }
  return ordered;
};

const mergeNonBlankFields = (appRow, targetRow) => {
  const out = { ...appRow };
  if (!targetRow || typeof targetRow !== 'object') return out;
  Object.keys(targetRow).forEach((k) => {
    const val = targetRow[k];
    if (val !== undefined && val !== null && String(val).trim() !== '') {
      out[k] = val;
    } else if (!(k in out)) {
      out[k] = val;
    }
  });
  return out;
};

/**
 * Combines stacked Application Reports against either:
 * - 'odd': Single Result Excel Sheet (Odd Semesters 1, 3, 5)
 * - 'even': Camp Report(s) (Even Semesters 2, 4, 6), optionally enriched with ADES PRN -> Seat mapping
 */
export const mergeRevaluationDatasets = ({
  valuationType = 'odd',
  appRows = [],
  targetRows = [],
  adesRows = [],
  userDetails = DEFAULT_USER_DETAILS
}) => {
  const cleanedApps = cleanRowKeys(appRows);
  const cleanedTargets = cleanRowKeys(targetRows);

  if (cleanedApps.length === 0) {
    throw new Error('Uploaded Application Report(s) contain no data rows.');
  }
  if (cleanedTargets.length === 0) {
    throw new Error(
      valuationType === 'even'
        ? 'Uploaded Camp Report contains no data rows.'
        : 'Uploaded Result Excel Sheet contains no data rows.'
    );
  }

  const appPrnKey = findRowKey(cleanedApps, PRN_ALIASES);
  const appCourseCodeKey = findRowKey(cleanedApps, COURSE_CODE_ALIASES);
  if (!appPrnKey || !appCourseCodeKey) {
    throw new Error("Could not locate 'PRN number' or 'course code' columns in Application Reports.");
  }

  const targetPrnKey = findRowKey(cleanedTargets, PRN_ALIASES);
  const targetCourseCodeKey = findRowKey(cleanedTargets, COURSE_CODE_ALIASES);

  if (valuationType === 'odd') {
    if (!targetPrnKey || !targetCourseCodeKey) {
      throw new Error("Could not locate 'PRN' or 'Course Code' columns in Result Sheet.");
    }
  } else {
    if (!targetCourseCodeKey) {
      throw new Error("Could not locate 'Course Code' / 'Subject Code' column in Camp Report.");
    }
  }

  const paidApps = filterPaidApplicationRows(cleanedApps);
  if (paidApps.length === 0) {
    throw new Error('Merged dataset is empty after filtering for Paid transaction status.');
  }

  // For Even Semester Camp Valuation, restrict strictly to "Exact Match" rows if Match_Status exists
  const matchStatusKey = valuationType === 'even' ? findRowKey(cleanedTargets, MATCH_STATUS_ALIASES) : null;
  const hasExactMatchFilter = Boolean(matchStatusKey);
  const eligibleTargets = hasExactMatchFilter
    ? cleanedTargets.filter((row) => isExactMatchCampRow(row, matchStatusKey))
    : cleanedTargets;

  if (valuationType === 'even' && hasExactMatchFilter && eligibleTargets.length === 0) {
    throw new Error('Uploaded Camp Report(s) contain 0 "Exact Match" rows.');
  }

  // Check if Camp Report explicitly contains Assessment Type/Method columns
  const hasExplicitAssessmentCols =
    valuationType === 'even' &&
    eligibleTargets.some((r) =>
      Object.keys(r).some((k) => {
        const lower = k.toLowerCase();
        return lower.includes('assessment') && (lower.includes('type') || lower.includes('method'));
      })
    );

  const appSeatKey = findRowKey(cleanedApps, SEAT_ALIASES);
  const appNameKey = findStudentNameKey(cleanedApps);

  const targetSeatKey = valuationType === 'even' ? findRowKey(eligibleTargets, SEAT_ALIASES) : null;
  const targetNameKey = valuationType === 'even' ? findStudentNameKey(eligibleTargets) : null;
  const targetCourseBKey = valuationType === 'even' ? findRowKey(eligibleTargets, ['B_Course Code']) : null;
  const targetFacultyKey =
    valuationType === 'even' ? findRowKey(eligibleTargets, CAMP_FACULTY_ALIASES, { allowSubstring: false }) : null;
  const hasCampFacultyCol = Boolean(targetFacultyKey);
  const facultyLookup = hasCampFacultyCol ? buildFacultyIndexLookup(userDetails) : new Map();

  // Build fast O(1) lookup dictionaries
  const prnCourseMap = new Map();
  const seatCourseMap = new Map();
  const nameCourseMap = new Map();
  const courseOnlyMap = new Map();
  const hasStudentIdentifiersInTarget = Boolean(targetPrnKey || targetSeatKey || targetNameKey);
  const useCourseOnlyFallback = valuationType === 'even' && !hasStudentIdentifiersInTarget;

  eligibleTargets.forEach((row) => {
    if (valuationType === 'odd') {
      if (!matchesOddResultCondition(row)) return;
    } else if (!matchesCampRowCondition(row, hasExplicitAssessmentCols)) {
      return;
    }

    const courseVal =
      normalizeCourseCode(row[targetCourseCodeKey]) ||
      (targetCourseBKey ? normalizeCourseCode(row[targetCourseBKey]) : '');
    if (!courseVal) return;

    if (targetPrnKey) {
      const prnVal = normalizePrn(row[targetPrnKey]);
      if (prnVal) prnCourseMap.set(`${prnVal}_${courseVal}`, row);
    }
    if (targetSeatKey) {
      const seatVal = normalizePrn(row[targetSeatKey]);
      if (seatVal) seatCourseMap.set(`${seatVal}_${courseVal}`, row);
    }
    if (targetNameKey) {
      const nameVal = normalizePersonName(row[targetNameKey]);
      if (nameVal) nameCourseMap.set(`${nameVal}_${courseVal}`, row);
    }
    if (useCourseOnlyFallback) {
      courseOnlyMap.set(courseVal, row);
    }
  });

  const hasAdesReport = valuationType === 'even' && Array.isArray(adesRows) && adesRows.length > 0;
  const adesPrnToSeatMap = hasAdesReport ? extractPrnToSeatMap(adesRows) : new Map();

  const matchedFlags = [];
  let matchedCount = 0;
  let adesMappedCount = 0;
  let facultyMatchedCount = 0;
  const matchedStrategies = new Set();

  const mergedData = paidApps.map((appRow) => {
    const prnVal = normalizePrn(appRow[appPrnKey]);
    const adesSeatRaw = hasAdesReport && prnVal ? (adesPrnToSeatMap.get(prnVal) || '') : '';
    const existingAppSeatRaw =
      appSeatKey && appSeatKey !== appPrnKey ? String(appRow[appSeatKey] ?? '').trim() : '';
    const resolvedRegisterNo = adesSeatRaw || existingAppSeatRaw;
    if (adesSeatRaw) adesMappedCount++;

    const seatVal = normalizePrn(resolvedRegisterNo) || (appSeatKey ? normalizePrn(appRow[appSeatKey]) : '');
    const nameVal = appNameKey ? normalizePersonName(appRow[appNameKey]) : '';
    const courseVal = normalizeCourseCode(appRow[appCourseCodeKey]);

    let targetRow = null;
    if (courseVal) {
      if (prnVal && prnCourseMap.has(`${prnVal}_${courseVal}`)) {
        targetRow = prnCourseMap.get(`${prnVal}_${courseVal}`);
        matchedStrategies.add('PRN + Course');
      } else if (valuationType === 'even') {
        if (seatVal && seatCourseMap.has(`${seatVal}_${courseVal}`)) {
          targetRow = seatCourseMap.get(`${seatVal}_${courseVal}`);
          matchedStrategies.add(adesSeatRaw ? 'ADES Register No + Course' : 'Seat No + Course');
        } else if (prnVal && seatCourseMap.has(`${prnVal}_${courseVal}`)) {
          targetRow = seatCourseMap.get(`${prnVal}_${courseVal}`);
          matchedStrategies.add('Seat No + Course');
        } else if (nameVal && nameCourseMap.has(`${nameVal}_${courseVal}`)) {
          targetRow = nameCourseMap.get(`${nameVal}_${courseVal}`);
          matchedStrategies.add('Student Name + Course');
        } else if (useCourseOnlyFallback && courseOnlyMap.has(courseVal)) {
          targetRow = courseOnlyMap.get(courseVal);
          matchedStrategies.add('Course Code Allocation');
        }
      }
    }

    const isMatched = !!targetRow;
    matchedFlags.push(isMatched);
    if (isMatched) matchedCount++;

    const merged = mergeNonBlankFields(appRow, targetRow);
    if (hasCampFacultyCol) {
      const bFacultyRaw = targetRow ? targetRow[targetFacultyKey] : '';
      const matchedFaculty = bFacultyRaw ? facultyLookup.get(normalizeFacultyIndex(bFacultyRaw)) : null;
      if (matchedFaculty) facultyMatchedCount++;

      // Preserve applicant Name if present so enriching with faculty Name does not discard it
      if (
        Object.prototype.hasOwnProperty.call(appRow, 'Name') &&
        String(appRow['Name'] ?? '').trim() !== '' &&
        !('Applicant Name' in merged)
      ) {
        merged['Applicant Name'] = appRow['Name'];
      }
      merged['College Code'] = matchedFaculty?.collegeCode || '';
      merged['College Name'] = matchedFaculty?.collegeName || '';
      merged['College District'] = matchedFaculty?.collegeDistrict || '';
      merged['Name'] = matchedFaculty?.name || '';
      merged['Mobile'] = matchedFaculty?.mobile || '';
      merged['Email'] = matchedFaculty?.email || '';
      merged['Faculty Index'] = matchedFaculty?.facultyIndex || '';
    }

    return hasAdesReport
      ? insertRegisterNumberAfterPrn(merged, appPrnKey, resolvedRegisterNo)
      : merged;
  });

  const colSet = new Set();
  for (let i = 0; i < mergedData.length; i++) {
    const keys = Object.keys(mergedData[i]);
    for (let j = 0; j < keys.length; j++) colSet.add(keys[j]);
  }
  const mergedCols = Array.from(colSet);
  const matchMode =
    valuationType === 'odd'
      ? 'PRN + Course Code (Odd Sem Result Sheet)'
      : matchedStrategies.size > 0
      ? `${Array.from(matchedStrategies).join(' / ')} (Even Sem Camp)`
      : useCourseOnlyFallback
      ? 'Course Code (Even Sem Camp Allocation)'
      : hasAdesReport
      ? 'ADES Register No + Course Code (Even Sem Camp)'
      : targetSeatKey || targetNameKey
      ? 'Seat No / Student Name + Course Code (Even Sem Camp)'
      : 'PRN + Course Code (Even Sem Camp Report)';

  return {
    mergedData,
    mergedCols,
    matchedFlags,
    stats: {
      valuationType,
      totalAppRows: cleanedApps.length,
      paidAppRows: paidApps.length,
      targetRowsCount: eligibleTargets.length,
      totalRawCampRows: cleanedTargets.length,
      hasExactMatchFilter,
      hasAdesReport,
      adesMapSize: adesPrnToSeatMap.size,
      adesMappedCount,
      hasCampFacultyCol,
      facultyMatchedCount,
      matchedCount,
      unmatchedCount: paidApps.length - matchedCount,
      matchMode
    }
  };
};
