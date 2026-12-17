import * as XLSX from 'xlsx';

export const normalizeKey = (key) => String(key || '').toLowerCase().replace(/[^a-z0-9]/g, '');

export const getCell = (row, hMap = {}, ...aliases) => {
  if (!row || !hMap) return '';
  for (const alias of aliases) {
    const norm = normalizeKey(alias);
    const actualKey = hMap[norm];
    if (actualKey && row[actualKey] !== undefined && row[actualKey] !== null) {
      return row[actualKey];
    }
  }
  return '';
};

export const parseNumber = (val) => {
  if (val === null || val === undefined) return null;
  const s = String(val).trim();
  if (s === '') return null;
  const lower = s.toLowerCase();
  if (lower.includes('absent') || lower.includes('(ab)') || lower === 'ab') return null;
  if (lower.includes('malpractice') || lower.includes('(mp)') || lower === 'mp' || lower.includes('smp') || lower.includes('ehb')) return null;
  if (lower === 'held' || lower === 'missing') return null;
  const num = Number(s);
  return Number.isNaN(num) ? null : num;
};

const isAbsentValue = (val) => {
  const lower = String(val || '').trim().toLowerCase();
  return lower.includes('absent') || lower.includes('(ab)') || lower === 'ab';
};

const isMalpracticeValue = (val) => {
  const lower = String(val || '').trim().toLowerCase();
  return lower.includes('malpractice') || lower.includes('(mp)') || lower === 'mp' || lower.includes('smp') || lower.includes('ehb');
};

export const cleanCourseCode = (rawCode) => {
  if (!rawCode) return '';
  let code = String(rawCode).trim();
  code = code.replace(/^\s*[([{]\s*/, '').replace(/\s*[)\]}]\s*$/, '');
  code = code.replace(/[.#*_\-:;,]+/g, ' ');
  code = code.replace(/\s+/g, '');
  code = code.replace(/^[^a-zA-Z0-9]+|[^a-zA-Z0-9]+$/g, '');
  return code.toUpperCase();
};

export const cleanCourseName = (rawName) => {
  if (!rawName) return '';
  return String(rawName).trim().replace(/[#*_-]+$/g, '').trim();
};

export const scoreHeaderRow = (rowArray) => {
  if (!Array.isArray(rowArray)) return { score: 0, matchedHeaders: [] };
  let score = 0;
  const matchedHeaders = [];
  const normCols = rowArray.map(c => normalizeKey(c));

  if (normCols.some(c => c.includes('assessmentmethod') || c === 'am' || c === 'method')) {
    score += 12;
    matchedHeaders.push('Assessment Method');
  }
  if (normCols.some(c => c.includes('assessmenttype') || c === 'at' || c === 'type')) {
    score += 12;
    matchedHeaders.push('Assessment Type');
  }
  if (normCols.some(c => c.includes('atmaxmarks') || c.includes('maxmarks') || c.includes('maxmark'))) {
    score += 8;
    matchedHeaders.push('AT Max Marks');
  }
  if (normCols.some(c => c === 'marks' || c.includes('obtained') || c === 'mark')) {
    score += 8;
    matchedHeaders.push('Marks');
  }
  if (normCols.some(c => c.includes('eseoverall') || c.includes('esemax') || c.includes('esethmax') || c.includes('esethobtained'))) {
    score += 12;
    matchedHeaders.push('ESE Component');
  }
  if (normCols.some(c => c.includes('ceoverall') || c.includes('cemax') || c.includes('cethmax') || c.includes('cethobtained'))) {
    score += 12;
    matchedHeaders.push('CE Component');
  }
  if (normCols.some(c => c.includes('courseoverall') || c.includes('overallmax') || c.includes('overallmin'))) {
    score += 10;
    matchedHeaders.push('Course Overall');
  }
  if (normCols.some(c => c.includes('coursecode') || c.includes('papercode') || c.includes('subjectcode'))) {
    score += 6;
    matchedHeaders.push('Course Code');
  }
  if (normCols.some(c => c.includes('coursename') || c.includes('papername') || c.includes('subjectname'))) {
    score += 6;
    matchedHeaders.push('Course Name');
  }
  if (normCols.some(c => c.includes('prn') || c.includes('registerno') || c.includes('studentid'))) {
    score += 6;
    matchedHeaders.push('PRN');
  }
  if (normCols.some(c => c.includes('seat') || c.includes('rollno'))) {
    score += 4;
    matchedHeaders.push('Seat Number');
  }
  if (normCols.some(c => c.includes('program') || c.includes('semester') || c.includes('term'))) {
    score += 4;
    matchedHeaders.push('Program Term');
  }
  if (normCols.some(c => c.includes('faculty') || c.includes('department'))) {
    score += 4;
    matchedHeaders.push('Faculty');
  }
  if (normCols.some(c => c === 'paper' || c === 'reason' || c.includes('studentname') || c.includes('absentstatus') || c.includes('umstatus'))) {
    score += 4;
    matchedHeaders.push('Student / Exception Field');
  }

  return { score, matchedHeaders };
};

export const parseSheetWithHeaderScan = (ws) => {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });
  if (!aoa || aoa.length === 0) {
    return { rows: [], headerMap: {}, headerRowIdx: 0, score: 0, matchedHeaders: [] };
  }

  let bestRowIdx = 0;
  let maxScore = -1;
  let bestMatchedHeaders = [];

  for (let r = 0; r < Math.min(aoa.length, 15); r++) {
    const rowArr = aoa[r];
    if (!Array.isArray(rowArr) || rowArr.length === 0) continue;
    const { score, matchedHeaders } = scoreHeaderRow(rowArr);
    if (score > maxScore) {
      maxScore = score;
      bestRowIdx = r;
      bestMatchedHeaders = matchedHeaders;
    }
  }

  const rawHeaders = aoa[bestRowIdx] || [];
  const headerMap = {};
  const validHeaderIndices = [];

  rawHeaders.forEach((colName, idx) => {
    const name = String(colName || '').trim();
    if (name) {
      headerMap[normalizeKey(name)] = name;
      validHeaderIndices.push({ idx, name });
    }
  });

  const numCols = validHeaderIndices.length;
  const rows = [];
  for (let r = bestRowIdx + 1; r < aoa.length; r++) {
    const rowArr = aoa[r];
    if (!Array.isArray(rowArr) || rowArr.length === 0) continue;
    let hasValue = false;
    for (let c = 0; c < rowArr.length; c++) {
      const v = rowArr[c];
      if (v !== '' && v !== null && v !== undefined) {
        hasValue = true;
        break;
      }
    }
    if (!hasValue) continue;
    const rowObj = {};
    for (let c = 0; c < numCols; c++) {
      const { idx, name } = validHeaderIndices[c];
      rowObj[name] = rowArr[idx] !== undefined ? rowArr[idx] : '';
    }
    rows.push(rowObj);
  }

  return { rows, headerMap, headerRowIdx: bestRowIdx, score: maxScore, matchedHeaders: bestMatchedHeaders };
};

export const isAlreadyAggregatedSheet = (hMap) => {
  if (!hMap) return false;
  const keys = Object.keys(hMap);
  const hasEseOverall = keys.some(k => k.includes('eseoverall') || k.includes('esemax') || k.includes('esethmax'));
  const hasCourseOverall = keys.some(k => k.includes('courseoverall') || k.includes('overallmax') || k.includes('overallmin'));
  const hasRawAssessment = keys.some(k => k === 'assessmentmethod' || k === 'am' || k.includes('assessmenttype') || k === 'at');
  return (hasEseOverall || hasCourseOverall) && !hasRawAssessment;
};

export const getAbsentEntry = (prn, seat, code, absentMap) => {
  if (!absentMap || absentMap.size === 0) return null;
  const normCode = normalizeKey(code);
  if (!normCode) return null;

  const normPrn = normalizeKey(prn);
  if (normPrn) {
    const entry = absentMap.get(`${normPrn}___${normCode}`);
    if (entry) return entry;
  }

  const normSeat = normalizeKey(seat);
  if (normSeat) {
    const entry = absentMap.get(`${normSeat}___${normCode}`);
    if (entry) return entry;
  }

  return null;
};

export const buildAbsentLookup = (rows, headerMap = {}, existing = null) => {
  const map = existing?.map instanceof Map ? existing.map : new Map();
  const list = Array.isArray(existing?.list) ? existing.list : [];

  (rows || []).forEach((r) => {
    const prn = String(getCell(r, headerMap, 'PRN', 'PRN Number', 'PRNNo', 'RegisterNo', 'RegNo', 'StudentID') || r['PRN'] || '').trim();
    const seat = String(getCell(r, headerMap, 'Seat Number', 'SeatNumber', 'SeatNo', 'Seat_Number', 'RollNo', 'Roll Number') || r['Seat Number'] || '').trim();
    const rawCode = String(getCell(r, headerMap, 'Course Code', 'CourseCode', 'PaperCode', 'SubjectCode', 'Course') || r['Course Code'] || '').trim();
    const code = cleanCourseCode(rawCode);
    const courseName = String(getCell(r, headerMap, 'Course Name', 'CourseName', 'PaperName', 'SubjectName') || r['Course Name'] || '').trim();
    const studentName = String(getCell(r, headerMap, 'Student Name', 'StudentName', 'Name', 'CandidateName') || r['Student Name'] || '').trim();
    const am = String(getCell(r, headerMap, 'AM', 'Assessment Method', 'AssessmentMethod') || r['AM'] || '').trim().toUpperCase();
    const at = String(getCell(r, headerMap, 'AT', 'Assessment Type', 'AssessmentType') || r['AT'] || '').trim().toUpperCase();
    const status = String(getCell(r, headerMap, 'Absent Status (categorized as)', 'Absent Status', 'AbsentStatus', 'Status', 'Remarks') || r['Absent Status (categorized as)'] || '').trim() || 'Marked Absent During Mark Entry';

    const normCode = normalizeKey(code);
    const normPrn = normalizeKey(prn);
    const normSeat = normalizeKey(seat);

    const isEseTh = (am.includes('ESE') || !am) && (at.includes('TH') || !at);
    const isEsePr = am.includes('ESE') && at.includes('PR');
    const isCeTh = am.includes('CE') && at.includes('TH');
    const isCePr = am.includes('CE') && at.includes('PR');
    const isWholeEse = am.includes('ESE') && !at;
    const isWholeCourse = !am && !at;

    const details = {
      studentName,
      prn,
      seat,
      code,
      courseName,
      am: am || 'ESE',
      at: at || 'TH',
      status,
      isEseTh: isEseTh || isWholeEse || isWholeCourse,
      isEsePr: isEsePr || isWholeEse || isWholeCourse,
      isCeTh: isCeTh || isWholeCourse,
      isCePr: isCePr || isWholeCourse,
      isAbsentOverall: isEseTh || isEsePr || isWholeEse || isWholeCourse
    };

    if (normPrn && normCode) map.set(`${normPrn}___${normCode}`, details);
    if (normSeat && normCode) map.set(`${normSeat}___${normCode}`, details);
    if (normCode && (normPrn || normSeat)) list.push(details);
  });

  return { map, list };
};

export const getMalpracticeEntry = (prn, seat, code, malpracticeMap) => {
  if (!malpracticeMap || malpracticeMap.size === 0) return null;
  const normCode = normalizeKey(code);
  if (!normCode) return null;

  const normPrn = normalizeKey(prn);
  if (normPrn) {
    const entry = malpracticeMap.get(`${normPrn}___${normCode}`);
    if (entry) return entry;
  }

  const normSeat = normalizeKey(seat);
  if (normSeat) {
    const entry = malpracticeMap.get(`${normSeat}___${normCode}`);
    if (entry) return entry;
  }

  return null;
};

export const buildMalpracticeLookup = (rows, headerMap = {}, existing = null) => {
  const map = existing?.map instanceof Map ? existing.map : new Map();
  const list = Array.isArray(existing?.list) ? existing.list : [];

  (rows || []).forEach((r) => {
    const prn = String(getCell(r, headerMap, 'PRN', 'PRN Number', 'PRNNo', 'RegisterNo', 'RegNo', 'StudentID') || r['PRN'] || '').trim();
    const seat = String(getCell(r, headerMap, 'Seat Number', 'SeatNumber', 'SeatNo', 'Seat_Number', 'RollNo', 'Roll Number') || r['Seat Number'] || '').trim();
    const rawCode = String(getCell(r, headerMap, 'Course Code', 'CourseCode', 'PaperCode', 'SubjectCode', 'Course') || r['Course Code'] || '').trim();
    const code = cleanCourseCode(rawCode);
    const courseName = String(getCell(r, headerMap, 'Course Name', 'CourseName', 'PaperName', 'SubjectName') || r['Course Name'] || '').trim();
    const studentName = String(getCell(r, headerMap, 'Student Name', 'StudentName', 'Name', 'CandidateName') || r['Student Name'] || '').trim();
    const am = String(getCell(r, headerMap, 'AM', 'Assessment Method', 'AssessmentMethod') || r['AM'] || '').trim().toUpperCase();
    const at = String(getCell(r, headerMap, 'AT', 'Assessment Type', 'AssessmentType') || r['AT'] || '').trim().toUpperCase();
    const status = String(getCell(r, headerMap, 'Status (e.g., Unresolved, Resolved, SPC, CPC,NP)', 'Status', 'UM Status', 'Malpractice Status') || r['Status (e.g., Unresolved, Resolved, SPC, CPC,NP)'] || r['Status'] || '').trim() || 'EHB';
    const remarks = String(getCell(r, headerMap, 'Description / Remarks', 'Description', 'Remarks', 'Description/Remarks') || r['Description / Remarks'] || r['Remarks'] || '').trim();
    const umMarkedDate = String(getCell(r, headerMap, 'UM Marked Date', 'UMMarkedDate', 'Marked Date', 'Date') || r['UM Marked Date'] || '').trim();

    const normCode = normalizeKey(code);
    const normPrn = normalizeKey(prn);
    const normSeat = normalizeKey(seat);

    const isEseTh = (am.includes('ESE') || !am) && (at.includes('TH') || !at);
    const isEsePr = am.includes('ESE') && at.includes('PR');
    const isCeTh = am.includes('CE') && at.includes('TH');
    const isCePr = am.includes('CE') && at.includes('PR');
    const isWholeEse = am.includes('ESE') && !at;
    const isWholeCourse = !am && !at;

    const details = {
      studentName,
      prn,
      seat,
      code,
      courseName,
      am: am || 'ESE',
      at: at || 'TH',
      status,
      remarks,
      umMarkedDate,
      isEseTh: isEseTh || isWholeEse || isWholeCourse,
      isEsePr: isEsePr || isWholeEse || isWholeCourse,
      isCeTh: isCeTh || isWholeCourse,
      isCePr: isCePr || isWholeCourse,
      isMalpracticeOverall: isEseTh || isEsePr || isWholeEse || isWholeCourse
    };

    if (normPrn && normCode) map.set(`${normPrn}___${normCode}`, details);
    if (normSeat && normCode) map.set(`${normSeat}___${normCode}`, details);
    if (normCode && (normPrn || normSeat)) list.push(details);
  });

  return { map, list };
};

export const getHeldbackEntry = (prn, seat, code, heldbackMap) => {
  if (!heldbackMap || heldbackMap.size === 0) return null;
  const normPrn = normalizeKey(prn);
  const normSeat = normalizeKey(seat);
  const normCode = normalizeKey(code);

  // 1. Check term-level heldback (applies to ALL papers for student)
  if (normPrn) {
    const termEntry = heldbackMap.get(`${normPrn}___ALL`);
    if (termEntry) return termEntry;
  }
  if (normSeat) {
    const termEntry = heldbackMap.get(`${normSeat}___ALL`);
    if (termEntry) return termEntry;
  }

  // 2. Check specific paper heldback
  if (normCode) {
    if (normPrn) {
      const paperEntry = heldbackMap.get(`${normPrn}___${normCode}`);
      if (paperEntry) return paperEntry;
    }
    if (normSeat) {
      const paperEntry = heldbackMap.get(`${normSeat}___${normCode}`);
      if (paperEntry) return paperEntry;
    }
  }

  return null;
};

export const buildHeldbackLookup = (rows, headerMap = {}, existing = null) => {
  const map = existing?.map instanceof Map ? existing.map : new Map();
  const list = Array.isArray(existing?.list) ? existing.list : [];

  (rows || []).forEach((r) => {
    const prn = String(getCell(r, headerMap, 'PRN', 'PRN Number', 'PRNNo', 'RegisterNo', 'RegNo', 'StudentID') || r['PRN'] || '').trim();
    const seat = String(getCell(r, headerMap, 'Seat Number', 'SeatNumber', 'SeatNo', 'Seat_Number', 'RollNo', 'Roll Number') || r['Seat Number'] || '').trim();
    const reason = String(getCell(r, headerMap, 'Reason', 'Heldback Reason', 'HeldbackReason', 'Remarks', 'Description') || r['Reason'] || '').trim() || 'APC Heldback';
    const studentName = String(getCell(r, headerMap, 'Student Name', 'StudentName', 'Name', 'CandidateName') || r['Student Name'] || '').trim();
    const rawPaper = String(getCell(r, headerMap, 'Paper', 'Course Code', 'CourseCode', 'PaperCode', 'SubjectCode', 'Course') || r['Paper'] || '').trim();
    const assessmentType = String(getCell(r, headerMap, 'Assessment Type', 'AssessmentType', 'AT') || r['Assessment Type'] || '').trim();
    const tlm = String(getCell(r, headerMap, 'Teaching Learning Method', 'TeachingLearningMethod', 'TLM') || r['Teaching Learning Method'] || '').trim();
    const am = String(getCell(r, headerMap, 'Assessment Method', 'AssessmentMethod', 'AM') || r['Assessment Method'] || '').trim();

    const paperLower = rawPaper.toLowerCase();
    const atLower = assessmentType.toLowerCase();
    const isTermLevel =
      !rawPaper ||
      paperLower.includes('term-level') ||
      paperLower.includes('term level') ||
      atLower.includes('term-level') ||
      atLower.includes('term level') ||
      paperLower === 'heldback' ||
      paperLower === 'all';

    const paper = isTermLevel ? rawPaper : cleanCourseCode(rawPaper);
    const normPrn = normalizeKey(prn);
    const normSeat = normalizeKey(seat);
    const normPaper = normalizeKey(paper);

    const details = {
      studentName,
      prn,
      seat,
      reason,
      assessmentType,
      paper,
      tlm,
      am,
      isTermLevel
    };

    if (isTermLevel) {
      if (normPrn) map.set(`${normPrn}___ALL`, details);
      if (normSeat) map.set(`${normSeat}___ALL`, details);
    } else {
      if (normPrn && normPaper) map.set(`${normPrn}___${normPaper}`, details);
      if (normSeat && normPaper) map.set(`${normSeat}___${normPaper}`, details);
    }

    if (normPrn || normSeat) {
      list.push(details);
    }
  });

  return { map, list };
};

/**
 * Evaluates raw assessment rows OR pre-aggregated ADES result rows into normalized student-course records
 * containing dual pass deficits (30% ESE & 35% Aggregate) ready for +0..+10 moderation simulation.
 * Precedence matches ADES Result Calculator: Heldback -> Malpractice -> Absent -> Missing Component.
 */
export const buildSimulationRecordsFromRows = (rows, currentHeaderMap, options = {}) => {
  if (!rows || rows.length === 0) return [];
  const { absentMap = null, malpracticeMap = null, heldbackMap = null } = options || {};
  const isAgg = isAlreadyAggregatedSheet(currentHeaderMap);
  const courseProfiles = new Map();

  // Pass 1: Build expected component maxes & requirements per course
  rows.forEach((row) => {
    const rawCode = String(getCell(row, currentHeaderMap, 'Course Code', 'CourseCode', 'PaperCode', 'SubjectCode', 'Course') || '').trim();
    const code = cleanCourseCode(rawCode);
    const norm = normalizeKey(code);
    if (!norm) return;

    if (!courseProfiles.has(norm)) {
      courseProfiles.set(norm, {
        courseCode: code,
        eseMax: 0,
        eseThMax: 0,
        esePrMax: 0,
        ceMax: 0,
        ceThMax: 0,
        cePrMax: 0,
        courseMax: 0,
        hasSeenEseTh: false,
        hasSeenEsePr: false,
        hasSeenCeTh: false,
        hasSeenCePr: false,
        requiresEseTh: false,
        requiresEsePr: false,
        requiresCeTh: false,
        requiresCePr: false,
        maxMarks: { ESE_TH: 0, ESE_PR: 0, CE_TH: 0, CE_PR: 0 }
      });
    }

    const prof = courseProfiles.get(norm);
    if (isAgg) {
      const eseMaxRaw = parseNumber(getCell(row, currentHeaderMap, 'ESE - Max', 'ESEMax', 'ESE Max', 'ESE_Max'));
      const eseThM = parseNumber(getCell(row, currentHeaderMap, 'ESE - TH Max', 'ESETHMax', 'ESE TH Max', 'ESE_TH_Max'));
      const esePrM = parseNumber(getCell(row, currentHeaderMap, 'ESE - PR Max', 'ESEPRMax', 'ESE PR Max', 'ESE_PR_Max'));
      const ceMaxRaw = parseNumber(getCell(row, currentHeaderMap, 'CE - Max', 'CEMax', 'CE Max', 'CE_Max'));
      const ceThM = parseNumber(getCell(row, currentHeaderMap, 'CE - TH Max', 'CETHMax', 'CE TH Max', 'CE_TH_Max'));
      const cePrM = parseNumber(getCell(row, currentHeaderMap, 'CE - PR Max', 'CEPRMax', 'CE PR Max', 'CE_PR_Max'));
      const overallMaxRaw = parseNumber(getCell(row, currentHeaderMap, 'Overall Maximum', 'OverallMaximum', 'OverallMax', 'Course Max', 'CourseMax', 'Total Max'));

      if (eseMaxRaw !== null && eseMaxRaw > 0) prof.eseMax = Math.max(prof.eseMax, eseMaxRaw);
      if (eseThM !== null && eseThM > 0) {
        prof.hasSeenEseTh = true;
        prof.eseThMax = Math.max(prof.eseThMax, eseThM);
        prof.maxMarks.ESE_TH = Math.max(prof.maxMarks.ESE_TH, eseThM);
      }
      if (esePrM !== null && esePrM > 0) {
        prof.hasSeenEsePr = true;
        prof.esePrMax = Math.max(prof.esePrMax, esePrM);
        prof.maxMarks.ESE_PR = Math.max(prof.maxMarks.ESE_PR, esePrM);
      }
      if (ceMaxRaw !== null && ceMaxRaw > 0) prof.ceMax = Math.max(prof.ceMax, ceMaxRaw);
      if (ceThM !== null && ceThM > 0) {
        prof.hasSeenCeTh = true;
        prof.ceThMax = Math.max(prof.ceThMax, ceThM);
        prof.maxMarks.CE_TH = Math.max(prof.maxMarks.CE_TH, ceThM);
      }
      if (cePrM !== null && cePrM > 0) {
        prof.hasSeenCePr = true;
        prof.cePrMax = Math.max(prof.cePrMax, cePrM);
        prof.maxMarks.CE_PR = Math.max(prof.maxMarks.CE_PR, cePrM);
      }
      if (overallMaxRaw !== null && overallMaxRaw > 0) prof.courseMax = Math.max(prof.courseMax, overallMaxRaw);
    } else {
      const methodRaw = String(getCell(row, currentHeaderMap, 'Assessment Method', 'AssessmentMethod', 'AM', 'Method', 'Assessment_Method') || '').trim().toUpperCase();
      const typeRaw = String(getCell(row, currentHeaderMap, 'Assessment Type', 'AssessmentType', 'AT', 'Type', 'Assessment_Type') || '').trim().toUpperCase();
      const amMaxRaw = parseNumber(getCell(row, currentHeaderMap, 'AM Max Marks', 'AMMaxMarks', 'AM Max', 'AMMax', 'AM_Max_Marks', 'Method Max Marks', 'Method Max'));
      const atMaxRaw = parseNumber(getCell(row, currentHeaderMap, 'AT Max Marks', 'ATMaxMarks', 'MaxMarks', 'Max Marks', 'Max', 'AT Max', 'AT_Max_Marks'));
      const courseMaxRaw = parseNumber(getCell(row, currentHeaderMap, 'Course Max', 'CourseMax', 'Overall Maximum', 'OverallMax', 'Total Max'));

      const method = (methodRaw.includes('CE') || methodRaw.includes('CA') || methodRaw.includes('IA') || methodRaw.includes('CCA') || methodRaw.includes('INTERNAL'))
        ? 'CE'
        : 'ESE';
      const type = (typeRaw.includes('PR') || typeRaw.includes('PRACTICAL') || typeRaw.includes('VIVA') || typeRaw.includes('LAB'))
        ? 'PR'
        : 'TH';

      if (method === 'ESE') {
        if (amMaxRaw !== null && amMaxRaw > 0) prof.eseMax = Math.max(prof.eseMax, amMaxRaw);
        if (type === 'TH') {
          prof.hasSeenEseTh = true;
          if (atMaxRaw !== null && atMaxRaw > 0) {
            prof.eseThMax = Math.max(prof.eseThMax, atMaxRaw);
            prof.maxMarks.ESE_TH = Math.max(prof.maxMarks.ESE_TH, atMaxRaw);
          }
        } else {
          prof.hasSeenEsePr = true;
          if (atMaxRaw !== null && atMaxRaw > 0) {
            prof.esePrMax = Math.max(prof.esePrMax, atMaxRaw);
            prof.maxMarks.ESE_PR = Math.max(prof.maxMarks.ESE_PR, atMaxRaw);
          }
        }
      } else {
        if (amMaxRaw !== null && amMaxRaw > 0) prof.ceMax = Math.max(prof.ceMax, amMaxRaw);
        if (type === 'TH') {
          prof.hasSeenCeTh = true;
          if (atMaxRaw !== null && atMaxRaw > 0) {
            prof.ceThMax = Math.max(prof.ceThMax, atMaxRaw);
            prof.maxMarks.CE_TH = Math.max(prof.maxMarks.CE_TH, atMaxRaw);
          }
        } else {
          prof.hasSeenCePr = true;
          if (atMaxRaw !== null && atMaxRaw > 0) {
            prof.cePrMax = Math.max(prof.cePrMax, atMaxRaw);
            prof.maxMarks.CE_PR = Math.max(prof.maxMarks.CE_PR, atMaxRaw);
          }
        }
      }
      if (courseMaxRaw !== null && courseMaxRaw > 0) prof.courseMax = Math.max(prof.courseMax, courseMaxRaw);
    }
  });

  courseProfiles.forEach((prof) => {
    if (prof.courseMax > 0) {
      if (prof.eseMax > 0 && prof.ceMax === 0 && prof.courseMax > prof.eseMax) prof.ceMax = prof.courseMax - prof.eseMax;
      else if (prof.ceMax > 0 && prof.eseMax === 0 && prof.courseMax > prof.ceMax) prof.eseMax = prof.courseMax - prof.ceMax;
    } else if (prof.eseMax > 0 || prof.ceMax > 0) {
      prof.courseMax = prof.eseMax + prof.ceMax;
    }

    if (prof.eseMax > 0) {
      if (prof.eseThMax > 0 && prof.eseMax > prof.eseThMax) {
        prof.requiresEseTh = true;
        prof.requiresEsePr = true;
        if (prof.esePrMax === 0) prof.esePrMax = prof.eseMax - prof.eseThMax;
        prof.maxMarks.ESE_PR = Math.max(prof.maxMarks.ESE_PR, prof.esePrMax);
      } else if (prof.eseThMax > 0 && prof.eseMax === prof.eseThMax) {
        prof.requiresEseTh = true;
      } else if (prof.esePrMax > 0 && prof.eseMax === prof.esePrMax) {
        prof.requiresEsePr = true;
      } else {
        prof.requiresEseTh = prof.hasSeenEseTh || !prof.hasSeenEsePr;
        prof.requiresEsePr = prof.hasSeenEsePr;
      }
    } else if (prof.eseThMax > 0 || prof.esePrMax > 0 || prof.hasSeenEseTh || prof.hasSeenEsePr) {
      prof.requiresEseTh = prof.eseThMax > 0 || prof.hasSeenEseTh;
      prof.requiresEsePr = prof.esePrMax > 0 || prof.hasSeenEsePr;
      prof.eseMax = prof.eseThMax + prof.esePrMax;
    }

    if (prof.ceMax > 0) {
      if (prof.ceThMax > 0 && prof.ceMax > prof.ceThMax) {
        prof.requiresCeTh = true;
        prof.requiresCePr = true;
        if (prof.cePrMax === 0) prof.cePrMax = prof.ceMax - prof.ceThMax;
      } else if (prof.ceThMax > 0 && prof.ceMax === prof.ceThMax) {
        prof.requiresCeTh = true;
      } else if (prof.cePrMax > 0 && prof.ceMax === prof.cePrMax) {
        prof.requiresCePr = true;
      } else {
        prof.requiresCeTh = prof.hasSeenCeTh || !prof.hasSeenCePr;
        prof.requiresCePr = prof.hasSeenCePr;
      }
    } else if (prof.ceThMax > 0 || prof.cePrMax > 0 || prof.hasSeenCeTh || prof.hasSeenCePr) {
      prof.requiresCeTh = prof.ceThMax > 0 || prof.hasSeenCeTh;
      prof.requiresCePr = prof.cePrMax > 0 || prof.hasSeenCePr;
      prof.ceMax = prof.ceThMax + prof.cePrMax;
    }
  });

  const evaluateDeficits = ({ isHeld, isMalpractice, isAbsent, eseObtained, eseMax, eseMin, courseOverall, overallMax, overallMin }) => {
    if (isHeld || isMalpractice || isAbsent) {
      return {
        raw_ese_pass: false,
        raw_overall_pass: false,
        raw_course_pass: false,
        ese_deficit: 999,
        overall_deficit: 999
      };
    }
    const numEse = parseNumber(eseObtained) || 0;
    const eseHasNoMarks = (eseMax === 0 || eseMax === null) && numEse === 0;
    const ese_deficit = eseHasNoMarks ? 999 : Math.max(0, eseMin - numEse);
    const numOverall = parseNumber(courseOverall) || 0;
    const overallHasNoMarks = (overallMax === 0 || overallMax === null) && numOverall === 0;
    const overall_deficit = overallHasNoMarks ? 999 : Math.max(0, overallMin - numOverall);
    const raw_ese_pass = ese_deficit === 0;
    const raw_overall_pass = overall_deficit === 0;
    return {
      ese_deficit,
      overall_deficit,
      raw_ese_pass,
      raw_overall_pass,
      raw_course_pass: raw_ese_pass && raw_overall_pass
    };
  };

  if (isAgg) {
    return rows.map((row) => {
      const faculty = String(getCell(row, currentHeaderMap, 'Faculty', 'Fac', 'FacultyName', 'Department') || '').trim();
      const program = String(getCell(row, currentHeaderMap, 'Program Term Name', 'ProgramTermName', 'ProgramTerm', 'Program Term', 'Degree', 'Term', 'Semester') || '').trim();
      const seat = String(getCell(row, currentHeaderMap, 'Seat Number', 'SeatNumber', 'SeatNo', 'Seat_Number', 'RollNo', 'Roll Number') || '').trim();
      const prn = String(getCell(row, currentHeaderMap, 'PRN', 'PRN Number', 'PRNNo', 'RegisterNo', 'RegNo', 'StudentID') || '').trim();
      const rawStudentName = String(getCell(row, currentHeaderMap, 'Student Name', 'StudentName', 'Name of Student', 'Candidate Name', 'CandidateName') || '').trim();
      const code = cleanCourseCode(String(getCell(row, currentHeaderMap, 'Course Code', 'CourseCode', 'PaperCode', 'SubjectCode', 'Course') || '').trim());
      const name = cleanCourseName(String(getCell(row, currentHeaderMap, 'Course Name', 'CourseName', 'PaperName', 'SubjectName', 'CourseTitle') || '').trim());
      const prof = courseProfiles.get(normalizeKey(code));

      const rawEsePr = getCell(row, currentHeaderMap, 'ESE - PR Obtained', 'ESEPRObtained');
      const rawEseTh = getCell(row, currentHeaderMap, 'ESE - TH Obtained', 'ESETHObtained');
      const rawEseOverall = getCell(row, currentHeaderMap, 'ESE Overall', 'ESEOverall');
      const rawCePr = getCell(row, currentHeaderMap, 'CE - PR Obtained', 'CEPRObtained');
      const rawCeTh = getCell(row, currentHeaderMap, 'CE - TH Obtained', 'CETHObtained');
      const rawCeOverall = getCell(row, currentHeaderMap, 'CE Overall Marks ', 'CE Overall Marks', 'CEOverallMarks', 'CEOverall');
      const rawCourseOverall = getCell(row, currentHeaderMap, 'Course Overall Marks ', 'Course Overall Marks', 'CourseOverallMarks');
      const rawStatus = String(getCell(row, currentHeaderMap, 'Course Pass/Fail', 'Result Status', 'ResultStatus', 'Status') || '').trim().toLowerCase();

      const esePrMax = parseNumber(getCell(row, currentHeaderMap, 'ESE - PR Max', 'ESEPRMax')) ?? (prof?.requiresEsePr ? (prof?.maxMarks?.ESE_PR || 0) : 0);
      const eseThMax = parseNumber(getCell(row, currentHeaderMap, 'ESE - TH Max', 'ESETHMax')) ?? (prof?.requiresEseTh ? (prof?.maxMarks?.ESE_TH || 0) : 0);
      let eseMax = parseNumber(getCell(row, currentHeaderMap, 'ESE - Max', 'ESEMax'));
      if (eseMax === null) eseMax = esePrMax + eseThMax;
      if ((eseMax === null || eseMax === 0) && prof?.eseMax > 0) eseMax = prof.eseMax;
      const eseMin = parseNumber(getCell(row, currentHeaderMap, 'ESE - Min', 'ESEMin')) ?? Math.ceil(0.30 * (eseMax || 0));

      const has_ese_pr = esePrMax > 0 || (prof?.requiresEsePr ?? false);
      const has_ese_th = eseThMax > 0 || (prof?.requiresEseTh ?? false) || !has_ese_pr;
      const is_pr_only = has_ese_pr && !has_ese_th;

      const heldbackEntry = getHeldbackEntry(prn, seat, code, heldbackMap);
      const malpracticeEntry = !heldbackEntry && getMalpracticeEntry(prn, seat, code, malpracticeMap);
      const absentEntry = !heldbackEntry && !malpracticeEntry && getAbsentEntry(prn, seat, code, absentMap);
      const studentName = rawStudentName || heldbackEntry?.studentName || malpracticeEntry?.studentName || absentEntry?.studentName || '';

      const is_heldback = Boolean(heldbackEntry) || rawStatus.includes('heldback');
      const is_malpractice = (!heldbackEntry && Boolean(malpracticeEntry)) || (!heldbackEntry && (isMalpracticeValue(rawStatus) || isMalpracticeValue(rawEseOverall) || isMalpracticeValue(rawEseTh) || isMalpracticeValue(rawEsePr)));
      const is_absent = (!heldbackEntry && !malpracticeEntry && Boolean(absentEntry)) || (!heldbackEntry && !is_malpractice && (isAbsentValue(rawStatus) || isAbsentValue(rawEseOverall) || isAbsentValue(rawEseTh) || isAbsentValue(rawEsePr)));

      const isBlank = (v) => v === undefined || v === null || String(v).trim() === '';
      const hasCol = (...aliases) => aliases.some((a) => Boolean(currentHeaderMap?.[normalizeKey(a)]));
      const hasEsePrCol = hasCol('ESE - PR Obtained', 'ESEPRObtained');
      const hasEseThCol = hasCol('ESE - TH Obtained', 'ESETHObtained');
      const hasCePrCol = hasCol('CE - PR Obtained', 'CEPRObtained');
      const hasCeThCol = hasCol('CE - TH Obtained', 'CETHObtained');
      let is_held = (rawStatus.includes('held') && !rawStatus.includes('heldback')) || String(rawEseOverall || '').trim().toLowerCase() === 'held' || String(rawCourseOverall || '').trim().toLowerCase() === 'held';
      if (!is_held && !is_malpractice && !is_absent && prof) {
        if (
          (prof.requiresEsePr && (hasEsePrCol ? isBlank(rawEsePr) : isBlank(rawEseOverall))) ||
          (prof.requiresEseTh && (hasEseThCol ? isBlank(rawEseTh) : isBlank(rawEseOverall))) ||
          (prof.requiresCePr && (hasCePrCol ? isBlank(rawCePr) : isBlank(rawCeOverall))) ||
          (prof.requiresCeTh && (hasCeThCol ? isBlank(rawCeTh) : isBlank(rawCeOverall)))
        ) {
          is_held = true;
        }
      }

      const eseObtained = parseNumber(rawEseOverall) ?? ((parseNumber(rawEsePr) || 0) + (parseNumber(rawEseTh) || 0));
      const cePrMax = parseNumber(getCell(row, currentHeaderMap, 'CE - PR Max', 'CEPRMax')) ?? (prof?.cePrMax || 0);
      const ceThMax = parseNumber(getCell(row, currentHeaderMap, 'CE - TH Max', 'CETHMax')) ?? (prof?.ceThMax || 0);
      let ceMax = parseNumber(getCell(row, currentHeaderMap, 'CE - Max', 'CEMax'));
      if (ceMax === null) ceMax = cePrMax + ceThMax;
      if ((ceMax === null || ceMax === 0) && prof?.ceMax > 0) ceMax = prof.ceMax;
      const ceObtained = parseNumber(rawCeOverall) ?? ((parseNumber(rawCePr) || 0) + (parseNumber(rawCeTh) || 0));

      let overallMax = parseNumber(getCell(row, currentHeaderMap, 'Overall Maximum', 'OverallMaximum', 'OverallMax', 'Course Max'));
      if (overallMax === null || overallMax === 0) overallMax = (eseMax || 0) + (ceMax || 0);
      const overallMin = parseNumber(getCell(row, currentHeaderMap, 'Overall Minimum', 'OverallMinimum', 'OverallMin')) ?? Math.ceil(0.35 * overallMax);
      const courseOverall = parseNumber(rawCourseOverall) ?? (eseObtained + ceObtained);

      const status = evaluateDeficits({
        isHeld: is_held,
        isMalpractice: is_malpractice,
        isAbsent: is_absent,
        eseObtained,
        eseMax,
        eseMin,
        courseOverall,
        overallMax,
        overallMin
      });

      return {
        identifiers: { faculty, program, seat, prn, studentName, code, name },
        has_ese_th,
        has_ese_pr,
        is_pr_only,
        is_absent,
        is_malpractice,
        is_held,
        is_heldback,
        eseObtained,
        eseMax: eseMax || 0,
        eseMin,
        ceObtained,
        ceMax: ceMax || 0,
        courseOverall,
        overallMax: overallMax || 0,
        overallMin,
        ...status
      };
    }).filter(r => r.identifiers.code);
  }

  // Raw Assessment Grouping
  const groups = new Map();
  rows.forEach((row) => {
    const faculty = String(getCell(row, currentHeaderMap, 'Faculty', 'Fac', 'FacultyName', 'Department') || '').trim();
    const program = String(getCell(row, currentHeaderMap, 'Program Term Name', 'ProgramTermName', 'ProgramTerm', 'Program Term', 'Degree', 'Term', 'Semester') || '').trim();
    const seat = String(getCell(row, currentHeaderMap, 'Seat Number', 'SeatNumber', 'SeatNo', 'Seat_Number', 'RollNo', 'Roll Number') || '').trim();
    const prn = String(getCell(row, currentHeaderMap, 'PRN', 'PRN Number', 'PRNNo', 'RegisterNo', 'RegNo', 'StudentID') || '').trim();
    const studentName = String(getCell(row, currentHeaderMap, 'Student Name', 'StudentName', 'Name of Student', 'Candidate Name', 'CandidateName') || '').trim();
    const code = cleanCourseCode(String(getCell(row, currentHeaderMap, 'Course Code', 'CourseCode', 'PaperCode', 'SubjectCode', 'Course') || '').trim());
    const name = cleanCourseName(String(getCell(row, currentHeaderMap, 'Course Name', 'CourseName', 'PaperName', 'SubjectName', 'CourseTitle') || '').trim());
    if (!code) return;

    const methodRaw = String(getCell(row, currentHeaderMap, 'Assessment Method', 'AssessmentMethod', 'AM', 'Method', 'Assessment_Method') || '').trim().toUpperCase();
    const typeRaw = String(getCell(row, currentHeaderMap, 'Assessment Type', 'AssessmentType', 'AT', 'Type', 'Assessment_Type') || '').trim().toUpperCase();
    const rawMarksVal = getCell(row, currentHeaderMap, 'Marks', 'ObtainedMarks', 'Mark', 'Obtained');
    const marksNum = parseNumber(rawMarksVal);
    const atMaxRaw = parseNumber(getCell(row, currentHeaderMap, 'AT Max Marks', 'ATMaxMarks', 'MaxMarks', 'Max Marks', 'Max', 'AT Max', 'AT_Max_Marks'));

    const method = (methodRaw.includes('CE') || methodRaw.includes('CA') || methodRaw.includes('IA') || methodRaw.includes('CCA') || methodRaw.includes('INTERNAL'))
      ? 'CE'
      : 'ESE';
    const type = (typeRaw.includes('PR') || typeRaw.includes('PRACTICAL') || typeRaw.includes('VIVA') || typeRaw.includes('LAB'))
      ? 'PR'
      : 'TH';

    const groupKey = `${faculty}|||${program}|||${seat}|||${prn}|||${code}`;
    if (!groups.has(groupKey)) {
      groups.set(groupKey, { identifiers: { faculty, program, seat, prn, studentName, code, name }, components: {} });
    } else {
      if (name && name.length > groups.get(groupKey).identifiers.name.length) {
        groups.get(groupKey).identifiers.name = name;
      }
      if (studentName && studentName.length > groups.get(groupKey).identifiers.studentName.length) {
        groups.get(groupKey).identifiers.studentName = studentName;
      }
    }

    groups.get(groupKey).components[`${method}_${type}`] = {
      marks: marksNum,
      max: atMaxRaw,
      present: true,
      rawMarksVal
    };
  });

  const records = [];
  groups.forEach(({ identifiers, components }) => {
    const prof = courseProfiles.get(normalizeKey(identifiers.code));
    const isBlank = (v) => v === undefined || v === null || String(v).trim() === '';

    const heldbackEntry = getHeldbackEntry(identifiers.prn, identifiers.seat, identifiers.code, heldbackMap);
    const malpracticeEntry = !heldbackEntry && getMalpracticeEntry(identifiers.prn, identifiers.seat, identifiers.code, malpracticeMap);
    const absentEntry = !heldbackEntry && !malpracticeEntry && getAbsentEntry(identifiers.prn, identifiers.seat, identifiers.code, absentMap);
    const resolvedIdentifiers = {
      ...identifiers,
      studentName: identifiers.studentName || heldbackEntry?.studentName || malpracticeEntry?.studentName || absentEntry?.studentName || ''
    };

    const is_heldback = Boolean(heldbackEntry);
    let is_malpractice = !heldbackEntry && Boolean(malpracticeEntry);
    let is_absent = !heldbackEntry && !malpracticeEntry && Boolean(absentEntry);
    if (!heldbackEntry) {
      Object.values(components).forEach((comp) => {
        if (isMalpracticeValue(comp.rawMarksVal)) is_malpractice = true;
        else if (isAbsentValue(comp.rawMarksVal)) is_absent = true;
      });
      if (is_malpractice) is_absent = false;
    }

    let is_held = false;
    if (!is_malpractice && !is_absent && prof) {
      if (
        (prof.requiresEsePr && (!components.ESE_PR?.present || isBlank(components.ESE_PR.rawMarksVal))) ||
        (prof.requiresEseTh && (!components.ESE_TH?.present || isBlank(components.ESE_TH.rawMarksVal))) ||
        (prof.requiresCePr && (!components.CE_PR?.present || isBlank(components.CE_PR.rawMarksVal))) ||
        (prof.requiresCeTh && (!components.CE_TH?.present || isBlank(components.CE_TH.rawMarksVal)))
      ) {
        is_held = true;
      }
    }

    const esePrMax = components.ESE_PR?.max ?? (prof?.requiresEsePr ? (prof?.maxMarks?.ESE_PR || 0) : 0);
    const eseThMax = components.ESE_TH?.max ?? (prof?.requiresEseTh ? (prof?.maxMarks?.ESE_TH || 0) : 0);
    const eseMax = Math.max(esePrMax + eseThMax, prof?.eseMax || 0);
    const eseMin = Math.ceil(0.30 * eseMax);
    const eseObtained = (components.ESE_PR?.marks || 0) + (components.ESE_TH?.marks || 0);

    const cePrMax = components.CE_PR?.max ?? (prof?.requiresCePr ? (prof?.maxMarks?.CE_PR || 0) : 0);
    const ceThMax = components.CE_TH?.max ?? (prof?.requiresCeTh ? (prof?.maxMarks?.CE_TH || 0) : 0);
    const ceMax = Math.max(cePrMax + ceThMax, prof?.ceMax || 0);
    const ceObtained = (components.CE_PR?.marks || 0) + (components.CE_TH?.marks || 0);

    const overallMax = Math.max(eseMax + ceMax, prof?.courseMax || 0);
    const overallMin = Math.ceil(0.35 * overallMax);
    const courseOverall = eseObtained + ceObtained;

    const has_ese_pr = esePrMax > 0 || (prof?.requiresEsePr ?? false);
    const has_ese_th = eseThMax > 0 || (prof?.requiresEseTh ?? false) || !has_ese_pr;
    const is_pr_only = has_ese_pr && !has_ese_th;

    const status = evaluateDeficits({
      isHeld: is_held,
      isMalpractice: is_malpractice,
      isAbsent: is_absent,
      eseObtained,
      eseMax,
      eseMin,
      courseOverall,
      overallMax,
      overallMin
    });

    records.push({
      identifiers: resolvedIdentifiers,
      has_ese_th,
      has_ese_pr,
      is_pr_only,
      is_absent,
      is_malpractice,
      is_held,
      is_heldback,
      eseObtained,
      eseMax,
      eseMin,
      ceObtained,
      ceMax,
      courseOverall,
      overallMax,
      overallMin,
      ...status
    });
  });

  return records;
};

/**
 * Computes Course-Wise Pass Simulation (+0 to +10 Moderation Marks) enforcing both 30% ESE & 35% Overall rules.
 */
export const computeCourseSimulationData = (records, allowPrOnlyModeration = false) => {
  const map = new Map();

  records.forEach((rec) => {
    const code = rec.identifiers.code;
    const name = rec.identifiers.name;
    const faculty = rec.identifiers.faculty;
    const program = rec.identifiers.program;
    const norm = normalizeKey(code);
    if (!norm) return;

    if (!map.has(norm)) {
      const subjectInfo = extractSubjectFromCourseCode(code, program);
      map.set(norm, {
        normCode: norm,
        courseCode: code,
        courseName: name,
        faculty: faculty || '',
        program: program || '',
        subjectCode: subjectInfo.subjectCode,
        subjectName: subjectInfo.subjectName,
        hasEseTh: rec.has_ese_th ?? !rec.has_ese_pr,
        hasEsePr: rec.has_ese_pr ?? false,
        isPrOnly: rec.is_pr_only ?? false,
        isEligible: (rec.has_ese_th ?? !rec.has_ese_pr) || (rec.is_pr_only && allowPrOnlyModeration),
        eseMax: rec.eseMax || 0,
        eseMin: rec.eseMin || 0,
        overallMax: rec.overallMax || 0,
        overallMin: rec.overallMin || 0,
        totalStudents: 0,
        heldCount: 0,
        heldMissingCount: 0,
        heldbackCount: 0,
        absentCount: 0,
        malpracticeCount: 0,
        rawEsePassCount: 0,
        rawOverallPassCount: 0,
        rawPassCount: 0,
        esePassAtMod: Array(11).fill(0),
        overallPassAtMod: Array(11).fill(0),
        passCountAtMod: Array(11).fill(0)
      });
    }

    const item = map.get(norm);
    if ((!item.courseName || (name && name.length > item.courseName.length)) && name) {
      item.courseName = name;
    }
    item.hasEseTh = item.hasEseTh || !!rec.has_ese_th;
    item.hasEsePr = item.hasEsePr || !!rec.has_ese_pr;
    item.isPrOnly = item.hasEsePr && !item.hasEseTh;
    item.isEligible = item.hasEseTh || (item.isPrOnly && allowPrOnlyModeration);
    if ((rec.eseMax || 0) > (item.eseMax || 0)) {
      item.eseMax = rec.eseMax;
      item.eseMin = rec.eseMin || Math.ceil(0.3 * rec.eseMax);
    }
    if ((rec.overallMax || 0) > (item.overallMax || 0)) {
      item.overallMax = rec.overallMax;
      item.overallMin = rec.overallMin || Math.ceil(0.35 * rec.overallMax);
    }
    item.totalStudents++;

    if (rec.is_heldback && rec.is_held) {
      item.heldbackCount++;
      item.heldCount++;
      return;
    }
    if (rec.is_heldback) item.heldbackCount++;
    if (rec.is_held) {
      item.heldCount++;
      item.heldMissingCount++;
      return;
    }
    if (rec.is_malpractice) {
      item.malpracticeCount++;
      return;
    }
    if (rec.is_absent) {
      item.absentCount++;
      return;
    }

    const { ese_deficit, overall_deficit, raw_ese_pass, raw_overall_pass, raw_course_pass } = rec;
    if (raw_ese_pass) item.rawEsePassCount++;
    if (raw_overall_pass) item.rawOverallPassCount++;
    if (raw_course_pass) item.rawPassCount++;

    const isEligible = rec.has_ese_th || (rec.is_pr_only && allowPrOnlyModeration);
    for (let m = 0; m <= 10; m++) {
      const meetsEse = raw_ese_pass || (isEligible && ese_deficit <= m);
      const meetsOverall = raw_overall_pass || (isEligible && overall_deficit <= m);
      if (meetsEse) item.esePassAtMod[m]++;
      if (meetsOverall) item.overallPassAtMod[m]++;
      if (meetsEse && meetsOverall) item.passCountAtMod[m]++;
    }
  });

  return Array.from(map.values()).sort((a, b) => a.courseCode.localeCompare(b.courseCode));
};

export const computeSimulationTotals = (filteredCourses) => {
  let totalStudents = 0;
  let totalAbsent = 0;
  let totalMalpractice = 0;
  let totalHeldback = 0;
  let totalHeld = 0;
  let totalHeldMissing = 0;
  let rawEsePass = 0;
  let rawOverallPass = 0;
  let rawPass = 0;
  const modPass = Array(11).fill(0);

  filteredCourses.forEach((c) => {
    const heldback = c.heldbackCount || 0;
    const heldMissing = c.heldMissingCount ?? Math.max(0, (c.heldCount || 0) - heldback);
    totalStudents += c.totalStudents;
    totalAbsent += c.absentCount || 0;
    totalMalpractice += c.malpracticeCount || 0;
    totalHeldback += heldback;
    totalHeld += c.heldCount || 0;
    totalHeldMissing += heldMissing;
    rawEsePass += c.rawEsePassCount;
    rawOverallPass += c.rawOverallPassCount;
    rawPass += c.rawPassCount;
    for (let m = 0; m <= 10; m++) {
      modPass[m] += c.passCountAtMod[m];
    }
  });

  return {
    totalCourses: filteredCourses.length,
    totalStudents,
    totalAbsent,
    totalMalpractice,
    totalHeldback,
    totalHeld,
    totalHeldMissing,
    rawEsePass,
    rawEsePassPct: totalStudents > 0 ? ((rawEsePass / totalStudents) * 100).toFixed(1) : '0.0',
    rawOverallPass,
    rawOverallPassPct: totalStudents > 0 ? ((rawOverallPass / totalStudents) * 100).toFixed(1) : '0.0',
    rawPass,
    rawPassPct: totalStudents > 0 ? ((rawPass / totalStudents) * 100).toFixed(1) : '0.0',
    modPass,
    modPassPct: (m) => (totalStudents > 0 ? ((modPass[m] / totalStudents) * 100).toFixed(1) : '0.0'),
    rescuedAtMod: (m) => modPass[m] - rawPass
  };
};

export const buildSimulationExportWorkbook = (courseSimulationData) => {
  const headers = [
    'Faculty',
    'Program Term Name',
    'Course Code',
    'Course Name',
    'Component Type',
    'Total Students',
    'Absent (Ab)',
    'Malpractice (MP)',
    'Held (Heldback)',
    'Held (Missing Component)',
    '30% ESE Pass (0 Mod)',
    '30% ESE Pass %',
    '35% Overall Pass (0 Mod)',
    '35% Overall Pass %',
    'Normal Pass (Both 30% & 35% Met)',
    'Normal Pass %',
    '+1 Mod Pass (Both Met)',
    '+2 Mod Pass (Both Met)',
    '+3 Mod Pass (Both Met)',
    '+4 Mod Pass (Both Met)',
    '+5 Mod Pass (Both Met)',
    '+6 Mod Pass (Both Met)',
    '+7 Mod Pass (Both Met)',
    '+8 Mod Pass (Both Met)',
    '+9 Mod Pass (Both Met)',
    '+10 Mod Pass (Both Met)',
    '+10 Mod Pass %',
    'Max Rescued (+10)'
  ];

  const totals = computeSimulationTotals(courseSimulationData);
  const rows = courseSimulationData.map((c) => {
    const absent = c.absentCount || 0;
    const malpractice = c.malpracticeCount || 0;
    const heldback = c.heldbackCount || 0;
    const heldMissing = c.heldMissingCount ?? Math.max(0, (c.heldCount || 0) - heldback);
    const pct = (val) => (c.totalStudents > 0 ? `${((val / c.totalStudents) * 100).toFixed(2)}%` : '0.00%');
    const compType = (c.hasEseTh && c.hasEsePr)
      ? 'Theory & Practical (TH + PR)'
      : (c.isPrOnly ? 'Practical Only (PR)' : 'Theory (TH)');

    return [
      c.faculty,
      c.program,
      c.courseCode,
      c.courseName,
      compType,
      c.totalStudents,
      absent,
      malpractice,
      heldback,
      heldMissing,
      c.rawEsePassCount,
      pct(c.rawEsePassCount),
      c.rawOverallPassCount,
      pct(c.rawOverallPassCount),
      c.rawPassCount,
      pct(c.rawPassCount),
      c.passCountAtMod[1],
      c.passCountAtMod[2],
      c.passCountAtMod[3],
      c.passCountAtMod[4],
      c.passCountAtMod[5],
      c.passCountAtMod[6],
      c.passCountAtMod[7],
      c.passCountAtMod[8],
      c.passCountAtMod[9],
      c.passCountAtMod[10],
      pct(c.passCountAtMod[10]),
      (c.passCountAtMod[10] || 0) - (c.rawPassCount || 0)
    ];
  });

  const overallPct = (val) => (totals.totalStudents > 0 ? `${((val / totals.totalStudents) * 100).toFixed(2)}%` : '0.00%');
  const summaryRow = [
    'TOTAL / ALL COURSES',
    '-',
    '-',
    '-',
    '-',
    totals.totalStudents,
    totals.totalAbsent,
    totals.totalMalpractice,
    totals.totalHeldback,
    totals.totalHeldMissing,
    totals.rawEsePass,
    overallPct(totals.rawEsePass),
    totals.rawOverallPass,
    overallPct(totals.rawOverallPass),
    totals.rawPass,
    overallPct(totals.rawPass),
    totals.modPass[1],
    totals.modPass[2],
    totals.modPass[3],
    totals.modPass[4],
    totals.modPass[5],
    totals.modPass[6],
    totals.modPass[7],
    totals.modPass[8],
    totals.modPass[9],
    totals.modPass[10],
    overallPct(totals.modPass[10]),
    totals.rescuedAtMod(10)
  ];

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows, summaryRow]);
  ws['!cols'] = [
    { wch: 24 }, { wch: 24 }, { wch: 18 }, { wch: 32 }, { wch: 22 },
    { wch: 14 }, { wch: 14 }, { wch: 16 }, { wch: 18 }, { wch: 22 },
    { wch: 20 }, { wch: 15 }, { wch: 22 }, { wch: 16 }, { wch: 26 },
    { wch: 15 },
    { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 18 },
    { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 18 },
    { wch: 16 }, { wch: 16 }
  ];
  XLSX.utils.book_append_sheet(wb, ws, 'Course_Pass_Simulation');
  return wb;
};

export const createAbsentTemplateWorkbook = () => {
  const headers = [
    'Student Name', 'PRN', 'Seat Number', 'Program Name', 'Program Branch', 'Program Pattern',
    'Program Part Name', 'Program Term Name', 'Specialization', 'College Code', 'College Name',
    'Course Code', 'Course Name', 'TLM', 'AM', 'AT', 'Absent Status (categorized as)'
  ];
  const sampleRows = [
    ['STUDENT ALPHA', '2099010000000001', 'AA99ARTS001', 'Bachelor of Arts in Sample Studies', 'Humanities', 'FYUGP-2099', 'BA Year II', 'SEMESTER IV', '', 'AA', 'Alpha Arts College', 'XT9DSCSAM101', 'Introduction to Sample', 'Lec-Lab', 'ESE', 'TH', 'Marked Absent During Mark Entry']
  ];
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([headers, ...sampleRows]);
  XLSX.utils.book_append_sheet(wb, ws, 'Absent_Template');
  return wb;
};

export const createMalpracticeTemplateWorkbook = () => {
  const headers = [
    'Student Name', 'PRN', 'Seat Number', 'Program Name', 'Program Branch', 'Program Pattern',
    'Program Part Name', 'Program Term Name', 'Specialization', 'College Code', 'College Name',
    'Course Code', 'Center Name', 'Venue Name', 'Course Name', 'TLM', 'AM', 'AT',
    'Status (e.g., Unresolved, Resolved, SPC, CPC,NP)', 'Description / Remarks', 'UM Marked Date'
  ];
  const sampleRows = [
    ['STUDENT ALPHA', '2099010000000001', 'BB99COMM001', 'Bachelor of Commerce (Sample)', 'Commerce', 'FYUGP-2099', 'BCom Year II', 'SEMESTER IV', '', 'BB', 'Beta Commerce College', 'XT9DSCSAM201', '1', 'Beta Commerce College', 'Sample Studies', 'Lec-Lab', 'ESE', 'TH', 'EHB', 'malpractice sample entry', '01/01/2099']
  ];
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([headers, ...sampleRows]);
  XLSX.utils.book_append_sheet(wb, ws, 'Malpractice_Template');
  return wb;
};

export const createHeldbackTemplateWorkbook = () => {
  const headers = [
    'Seat Number', 'PRN', 'Reason', 'Assessment Type', 'College Code', 'Student Name',
    'Paper', 'College Name', 'Teaching Learning Method', 'Assessment Method'
  ];
  const sampleRows = [
    ['AA99ARTS001', '2099010000000001', 'APC WITHIN CONDONABLE LIMIT', 'Heldback at term-level', 'AA', 'STUDENT ALPHA', 'Heldback at term-level', 'Alpha Arts College', 'Heldback at term-level', 'Heldback at term-level'],
    ['BB99COMM001', '2099010000000002', 'Paper Heldback', 'TH', 'BB', 'STUDENT BETA', 'XT9DSCSAM201', 'Beta Commerce College', 'Lec', 'ESE']
  ];
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([headers, ...sampleRows]);
  XLSX.utils.book_append_sheet(wb, ws, 'Heldback_Template');
  return wb;
};

export const parseExceptionFiles = async (fileList, builderFn) => {
  const files = Array.from(fileList || []);
  const names = [];
  let acc = { map: new Map(), list: [] };

  for (const file of files) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellStyles: false, cellNF: false, cellHTML: false, sheetStubs: false });
    (wb?.SheetNames || []).forEach((sName) => {
      const ws = wb.Sheets[sName];
      const scanned = parseSheetWithHeaderScan(ws);
      if (scanned.rows && scanned.rows.length > 0) {
        acc = builderFn(scanned.rows, scanned.headerMap, acc);
      } else {
        const rawRows = XLSX.utils.sheet_to_json(ws, { defval: '', raw: true });
        if (rawRows.length > 0) {
          acc = builderFn(rawRows, {}, acc);
        }
      }
    });
    names.push(file.name);
  }

  return { ...acc, names };
};

/**
 * Computes Student-Course rows for student-wise simulation & side-by-side moderation level comparison (+0 to +10).
 */
export const computeStudentCourseSimulationData = (records, allowPrOnlyModeration = false) => {
  const rows = [];

  (records || []).forEach((rec, idx) => {
    const id = rec.identifiers || {};
    const hasEseTh = rec.has_ese_th ?? !rec.has_ese_pr;
    const hasEsePr = rec.has_ese_pr ?? false;
    const isPrOnly = rec.is_pr_only ?? (hasEsePr && !hasEseTh);
    const isEligible = hasEseTh || (isPrOnly && allowPrOnlyModeration);
    const compType = hasEseTh && hasEsePr ? 'TH + PR' : isPrOnly ? 'PR-Only' : 'TH';

    const isAbsent = Boolean(rec.is_absent);
    const isMalpractice = Boolean(rec.is_malpractice);
    const isHeldback = Boolean(rec.is_heldback);
    const isHeld = Boolean(rec.is_held);
    const isExcluded = isAbsent || isMalpractice || isHeld;

    let statusType = 'EVALUATED';
    let statusLabel = rec.raw_course_pass ? 'Pass (0 Mod)' : 'Fail (0 Mod)';
    if (isHeldback && isHeld) {
      statusType = 'HELDBACK_MISSING';
      statusLabel = 'Heldback (Missing)';
    } else if (isHeld) {
      statusType = 'HELD_MISSING';
      statusLabel = 'Held (Missing)';
    } else if (isMalpractice) {
      statusType = 'MALPRACTICE';
      statusLabel = 'Malpractice (MP)';
    } else if (isAbsent) {
      statusType = 'ABSENT';
      statusLabel = 'Absent (Ab)';
    } else if (isHeldback) {
      statusType = 'HELDBACK_EVAL';
      statusLabel = rec.raw_course_pass ? 'Pass (Heldback)' : 'Fail (Heldback)';
    }

    const passAtMod = Array(11).fill(false);
    if (!isExcluded) {
      for (let m = 0; m <= 10; m++) {
        const meetsEse = rec.raw_ese_pass || (isEligible && rec.ese_deficit <= m);
        const meetsOverall = rec.raw_overall_pass || (isEligible && rec.overall_deficit <= m);
        passAtMod[m] = Boolean(meetsEse && meetsOverall);
      }
    }

    const exactDeficit = isExcluded ? null : Math.max(rec.ese_deficit || 0, rec.overall_deficit || 0);
    let requiredMod = null;
    if (!isExcluded) {
      if (rec.raw_course_pass) requiredMod = 0;
      else if (isEligible && exactDeficit <= 10) requiredMod = exactDeficit;
    }

    const modCellToken = (m) => {
      if (isHeldback && isHeld) return 'HB-M';
      if (isHeld) return 'Held';
      if (isMalpractice) return 'MP';
      if (isAbsent) return 'Ab';
      return passAtMod[m] ? 'P' : 'F';
    };

    rows.push({
      id: `${normalizeKey(id.prn) || normalizeKey(id.seat) || idx}_${normalizeKey(id.code)}_${idx}`,
      prn: id.prn || '',
      seat: id.seat || '',
      studentName: id.studentName || '',
      faculty: id.faculty || '',
      program: id.program || '',
      courseCode: id.code || '',
      courseName: id.name || '',
      compType,
      isPrOnly,
      isEligible,
      eseObtained: rec.eseObtained ?? 0,
      eseMax: rec.eseMax ?? 0,
      eseMin: rec.eseMin ?? 0,
      ceObtained: rec.ceObtained ?? 0,
      ceMax: rec.ceMax ?? 0,
      courseOverall: rec.courseOverall ?? 0,
      overallMax: rec.overallMax ?? 0,
      overallMin: rec.overallMin ?? 0,
      eseDeficit: rec.ese_deficit ?? 0,
      overallDeficit: rec.overall_deficit ?? 0,
      exactDeficit,
      rawEsePass: Boolean(rec.raw_ese_pass),
      rawOverallPass: Boolean(rec.raw_overall_pass),
      rawCoursePass: Boolean(rec.raw_course_pass),
      isAbsent,
      isMalpractice,
      isHeldback,
      isHeld,
      isExcluded,
      statusType,
      statusLabel,
      requiredMod,
      passAtMod,
      modCellToken
    });
  });

  return rows.sort((a, b) => {
    const pCmp = (a.prn || a.seat).localeCompare(b.prn || b.seat);
    if (pCmp !== 0) return pCmp;
    return a.courseCode.localeCompare(b.courseCode);
  });
};

/**
 * Aggregates Student-Course rows per Student (PRN / Seat Number) so full-pass status can be compared across +0..+10.
 */
export const computeStudentSummarySimulationData = (records, allowPrOnlyModeration = false) => {
  const courseRows = Array.isArray(records) && records[0]?.passAtMod
    ? records
    : computeStudentCourseSimulationData(records, allowPrOnlyModeration);

  const map = new Map();
  courseRows.forEach((row, idx) => {
    const normPrn = normalizeKey(row.prn);
    const normSeat = normalizeKey(row.seat);
    const studentKey = normPrn || normSeat || `__anon_${idx}`;

    if (!map.has(studentKey)) {
      map.set(studentKey, {
        studentKey,
        prn: row.prn,
        seat: row.seat,
        studentName: row.studentName,
        faculty: row.faculty,
        program: row.program,
        totalCourses: 0,
        absentCourses: 0,
        malpracticeCourses: 0,
        heldbackCourses: 0,
        heldMissingCourses: 0,
        excludedCourses: 0,
        rawPassCourses: 0,
        passedCoursesAtMod: Array(11).fill(0),
        allPassedAtMod: Array(11).fill(false),
        minModForFullPass: null,
        maxDeficit: 0,
        courses: []
      });
    }

    const stu = map.get(studentKey);
    if (!stu.prn && row.prn) stu.prn = row.prn;
    if (!stu.seat && row.seat) stu.seat = row.seat;
    if (row.studentName && row.studentName.length > stu.studentName.length) stu.studentName = row.studentName;
    if (!stu.program && row.program) stu.program = row.program;
    if (!stu.faculty && row.faculty) stu.faculty = row.faculty;

    stu.totalCourses++;
    if (row.isAbsent) stu.absentCourses++;
    if (row.isMalpractice) stu.malpracticeCourses++;
    if (row.isHeldback) stu.heldbackCourses++;
    if (row.isHeld && !row.isHeldback) stu.heldMissingCourses++;
    if (row.isExcluded) stu.excludedCourses++;
    if (row.passAtMod[0]) stu.rawPassCourses++;
    for (let m = 0; m <= 10; m++) {
      if (row.passAtMod[m]) stu.passedCoursesAtMod[m]++;
    }
    if (!row.isExcluded && row.exactDeficit !== null) {
      stu.maxDeficit = Math.max(stu.maxDeficit, row.exactDeficit);
    }
    stu.courses.push(row);
  });

  map.forEach((stu) => {
    for (let m = 0; m <= 10; m++) {
      const fullPass = stu.totalCourses > 0 && stu.excludedCourses === 0 && stu.passedCoursesAtMod[m] === stu.totalCourses;
      stu.allPassedAtMod[m] = fullPass;
      if (fullPass && stu.minModForFullPass === null) {
        stu.minModForFullPass = m;
      }
    }
  });

  return Array.from(map.values()).sort((a, b) => (a.prn || a.seat).localeCompare(b.prn || b.seat));
};

/**
 * Computes comparative student-level and paper-level statistics between two moderation levels (+levelA vs +levelB).
 */
export const computeStudentComparisonStats = (studentSummaries, studentCourseRows, levelA = 0, levelB = 5) => {
  const fullPassAtMod = Array(11).fill(0);
  let newlyFullPassedStudents = 0;
  let studentsWithHeldback = 0;
  let studentsWithExclusions = 0;

  (studentSummaries || []).forEach((s) => {
    for (let m = 0; m <= 10; m++) {
      if (s.allPassedAtMod[m]) fullPassAtMod[m]++;
    }
    if (!s.allPassedAtMod[levelA] && s.allPassedAtMod[levelB]) {
      newlyFullPassedStudents++;
    }
    if (s.heldbackCourses > 0) studentsWithHeldback++;
    if (s.excludedCourses > 0) studentsWithExclusions++;
  });

  const attemptPassAtMod = Array(11).fill(0);
  let newlyPassedAttempts = 0;
  let absentCount = 0;
  let malpracticeCount = 0;
  let heldbackCount = 0;
  let heldMissingCount = 0;

  (studentCourseRows || []).forEach((r) => {
    for (let m = 0; m <= 10; m++) {
      if (r.passAtMod[m]) attemptPassAtMod[m]++;
    }
    if (!r.passAtMod[levelA] && r.passAtMod[levelB]) {
      newlyPassedAttempts++;
    }
    if (r.isAbsent) absentCount++;
    if (r.isMalpractice) malpracticeCount++;
    if (r.isHeldback) heldbackCount++;
    if (r.isHeld && !r.isHeldback) heldMissingCount++;
  });

  const studentsTotal = (studentSummaries || []).length;
  const attemptsTotal = (studentCourseRows || []).length;

  return {
    studentsTotal,
    attemptsTotal,
    fullPassAtMod,
    fullPassAtA: fullPassAtMod[levelA] || 0,
    fullPassAtB: fullPassAtMod[levelB] || 0,
    fullPassGain: (fullPassAtMod[levelB] || 0) - (fullPassAtMod[levelA] || 0),
    newlyFullPassedStudents,
    studentsWithHeldback,
    studentsWithExclusions,
    attemptPassAtMod,
    attemptPassAtA: attemptPassAtMod[levelA] || 0,
    attemptPassAtB: attemptPassAtMod[levelB] || 0,
    attemptGain: (attemptPassAtMod[levelB] || 0) - (attemptPassAtMod[levelA] || 0),
    newlyPassedAttempts,
    absentCount,
    malpracticeCount,
    heldbackCount,
    heldMissingCount,
    studentFullPassPct: (m) => (studentsTotal > 0 ? (((fullPassAtMod[m] || 0) / studentsTotal) * 100).toFixed(1) : '0.0'),
    attemptPassPct: (m) => (attemptsTotal > 0 ? (((attemptPassAtMod[m] || 0) / attemptsTotal) * 100).toFixed(1) : '0.0')
  };
};

export const buildStudentSimulationExportWorkbook = (studentSummaries, studentCourseRows, levelA = 0, levelB = 5) => {
  const wb = XLSX.utils.book_new();

  // Sheet 1: Student Summary (+0 to +10)
  const stuHeaders = [
    'PRN',
    'Seat Number',
    'Student Name',
    'Program Term Name',
    'Total Courses',
    'Absent (Ab)',
    'Malpractice (MP)',
    'Held (Heldback)',
    'Held (Missing Component)',
    'Normal Pass Courses (+0)',
    '+1 Passed',
    '+2 Passed',
    '+3 Passed',
    '+4 Passed',
    '+5 Passed',
    '+6 Passed',
    '+7 Passed',
    '+8 Passed',
    '+9 Passed',
    '+10 Passed',
    'Mod Needed (Full Pass)',
    `Compare (+${levelA} vs +${levelB})`,
    'Full Pass Status (+10)'
  ];

  const stuRows = (studentSummaries || []).map((s) => {
    const modLabel = s.excludedCourses > 0
      ? 'Excluded (Ab/MP/Missing)'
      : s.minModForFullPass !== null
        ? `+${s.minModForFullPass}`
        : '> +10 / Ineligible';
    const passA = s.allPassedAtMod[levelA];
    const passB = s.allPassedAtMod[levelB];
    const compareText = !passA && passB
      ? `Rescued at +${levelB}`
      : passA && passB
        ? `Already Pass (+${levelA})`
        : 'Not Full Pass';
    const status10 = s.excludedCourses > 0
      ? 'Blocked (Exception)'
      : s.allPassedAtMod[10]
        ? (s.heldbackCourses > 0 ? 'All Pass (Heldback)' : 'All Courses Pass')
        : 'Partial / Fail';

    return [
      s.prn,
      s.seat,
      s.studentName,
      s.program,
      s.totalCourses,
      s.absentCourses,
      s.malpracticeCourses,
      s.heldbackCourses,
      s.heldMissingCourses,
      s.passedCoursesAtMod[0],
      s.passedCoursesAtMod[1],
      s.passedCoursesAtMod[2],
      s.passedCoursesAtMod[3],
      s.passedCoursesAtMod[4],
      s.passedCoursesAtMod[5],
      s.passedCoursesAtMod[6],
      s.passedCoursesAtMod[7],
      s.passedCoursesAtMod[8],
      s.passedCoursesAtMod[9],
      s.passedCoursesAtMod[10],
      modLabel,
      compareText,
      status10
    ];
  });

  const wsStu = XLSX.utils.aoa_to_sheet([stuHeaders, ...stuRows]);
  wsStu['!cols'] = [
    { wch: 18 }, { wch: 16 }, { wch: 24 }, { wch: 26 }, { wch: 13 },
    { wch: 12 }, { wch: 14 }, { wch: 14 }, { wch: 18 }, { wch: 18 },
    { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 10 },
    { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 10 },
    { wch: 20 }, { wch: 20 }, { wch: 20 }
  ];
  XLSX.utils.book_append_sheet(wb, wsStu, 'Student_Summary');

  // Sheet 2: Student-Course Comparison (+0 to +10)
  const detailHeaders = [
    'PRN',
    'Seat Number',
    'Student Name',
    'Program Term Name',
    'Course Code',
    'Course Name',
    'Type',
    'ESE Obtained',
    'ESE Max',
    'ESE Min (30%)',
    'CE Obtained',
    'CE Max',
    'Course Overall',
    'Overall Max',
    'Overall Min (35%)',
    'ESE Deficit',
    'Overall Deficit',
    'Exception / Raw Status',
    'Mod Needed',
    '+0', '+1', '+2', '+3', '+4', '+5', '+6', '+7', '+8', '+9', '+10',
    `Change (+${levelA} -> +${levelB})`
  ];

  const detailRows = (studentCourseRows || []).map((r) => {
    const modNeeded = r.isExcluded
      ? 'Excluded'
      : r.requiredMod !== null
        ? `+${r.requiredMod}`
        : !r.isEligible
          ? 'PR-Only Excluded'
          : `Needs +${r.exactDeficit}`;
    const changeLabel = r.isExcluded
      ? r.statusLabel
      : !r.passAtMod[levelA] && r.passAtMod[levelB]
        ? `F -> P (+${r.requiredMod})`
        : r.passAtMod[levelA]
          ? 'Pass'
          : 'Fail';

    return [
      r.prn,
      r.seat,
      r.studentName,
      r.program,
      r.courseCode,
      r.courseName,
      r.compType,
      r.isAbsent ? 'Ab' : r.isMalpractice ? 'MP' : r.isHeld ? 'Held' : r.eseObtained,
      r.eseMax,
      r.eseMin,
      r.ceObtained,
      r.ceMax,
      r.isAbsent ? 'Ab' : r.isMalpractice ? 'MP' : r.isHeld ? 'Held' : r.courseOverall,
      r.overallMax,
      r.overallMin,
      r.isExcluded ? '-' : r.eseDeficit,
      r.isExcluded ? '-' : r.overallDeficit,
      r.statusLabel,
      modNeeded,
      ...Array.from({ length: 11 }, (_, m) => r.modCellToken(m)),
      changeLabel
    ];
  });

  const wsDetail = XLSX.utils.aoa_to_sheet([detailHeaders, ...detailRows]);
  wsDetail['!cols'] = [
    { wch: 18 }, { wch: 16 }, { wch: 24 }, { wch: 24 }, { wch: 16 }, { wch: 28 }, { wch: 10 },
    { wch: 12 }, { wch: 9 }, { wch: 13 }, { wch: 11 }, { wch: 9 }, { wch: 13 }, { wch: 11 }, { wch: 14 },
    { wch: 11 }, { wch: 13 }, { wch: 18 }, { wch: 14 },
    ...Array(11).fill({ wch: 5 }),
    { wch: 18 }
  ];
  XLSX.utils.book_append_sheet(wb, wsDetail, 'Student_Course_Comparison');

  return wb;
};

/**
 * Computes exact (+m) and cumulative (<= +m) passing counts across moderation steps 0..10
 * for both student-course attempts and student summaries.
 */
export const computeMarkChangeStepCounts = (courseRows, studentSummaries) => {
  const exactPaperCounts = Array(11).fill(0);
  const rescuedRangePaperCounts = Array(11).fill(0);
  const cumulativePaperCounts = Array(11).fill(0);
  const exactStudentFullPassCounts = Array(11).fill(0);
  const rescuedRangeStudentFullPassCounts = Array(11).fill(0);
  const anyPaperRescuedStudentCounts = Array(11).fill(0);
  const cumulativeStudentFullPassCounts = Array(11).fill(0);

  (courseRows || []).forEach((r) => {
    if (r.requiredMod !== null && r.requiredMod >= 0 && r.requiredMod <= 10) {
      exactPaperCounts[r.requiredMod]++;
    }
    for (let m = 0; m <= 10; m++) {
      if (r.passAtMod[m]) cumulativePaperCounts[m]++;
      if (m >= 1 && r.requiredMod !== null && r.requiredMod >= 1 && r.requiredMod <= m) {
        rescuedRangePaperCounts[m]++;
      }
    }
  });

  (studentSummaries || []).forEach((s) => {
    if (s.minModForFullPass !== null && s.minModForFullPass >= 0 && s.minModForFullPass <= 10) {
      exactStudentFullPassCounts[s.minModForFullPass]++;
    }
    for (let m = 0; m <= 10; m++) {
      if (s.allPassedAtMod[m]) cumulativeStudentFullPassCounts[m]++;
      if (m >= 1 && s.minModForFullPass !== null && s.minModForFullPass >= 1 && s.minModForFullPass <= m) {
        rescuedRangeStudentFullPassCounts[m]++;
      }
      if (s.courses?.some((c) => c.requiredMod === m)) {
        anyPaperRescuedStudentCounts[m]++;
      }
    }
  });

  return {
    exactPaperCounts,
    rescuedRangePaperCounts,
    cumulativePaperCounts,
    exactStudentFullPassCounts,
    rescuedRangeStudentFullPassCounts,
    anyPaperRescuedStudentCounts,
    cumulativeStudentFullPassCounts
  };
};

/**
 * Filters student-course attempts and student summaries for a selected moderation mark change (0..10).
 * Modes:
 *  - 'rescued_range': passes with +1..+m additional marks ONLY (excludes +0 Normal passes)
 *  - 'exact': newly passes specifically at exact +m
 *  - 'any_paper_exact': student has at least one paper rescued at exact +m
 *  - 'cumulative': all passes at <= +m (includes +0 Normal)
 */
export const filterStudentSimulationByMarkChange = ({
  studentCourseRows = [],
  studentSummaries = [],
  markChangeStep = 'ALL',
  markChangeMode = 'exact'
}) => {
  if (markChangeStep === 'ALL' || markChangeStep === null || markChangeStep === undefined) {
    return { filteredCourses: studentCourseRows, filteredSummaries: studentSummaries };
  }
  const m = Number(markChangeStep);
  if (Number.isNaN(m) || m < 0 || m > 10) {
    return { filteredCourses: studentCourseRows, filteredSummaries: studentSummaries };
  }

  const filteredCourses = studentCourseRows.filter((r) => {
    if (markChangeMode === 'rescued_range') {
      return m >= 1 && r.requiredMod !== null && r.requiredMod >= 1 && r.requiredMod <= m;
    }
    if (markChangeMode === 'cumulative') {
      return Boolean(r.passAtMod[m]);
    }
    return r.requiredMod === m;
  });

  const filteredSummaries = studentSummaries.filter((s) => {
    if (markChangeMode === 'rescued_range') {
      return m >= 1 && s.minModForFullPass !== null && s.minModForFullPass >= 1 && s.minModForFullPass <= m;
    }
    if (markChangeMode === 'cumulative') return Boolean(s.allPassedAtMod[m]);
    if (markChangeMode === 'any_paper_exact') return Boolean(s.courses?.some((c) => c.requiredMod === m));
    return s.minModForFullPass === m;
  });

  return { filteredCourses, filteredSummaries };
};

const formatMaxMarkValue = (val) => {
  const num = Number(val || 0);
  if (!Number.isFinite(num)) return '0';
  return Number.isInteger(num) ? String(num) : num.toFixed(2);
};

/**
 * Formats Course-Wise simulation rows into the 16-column Kannur University
 * Official Examination Statistics layout.
 */
export const buildOfficialCourseReportRows = (courseSimulationData = [], { includeHeldRemarks = true } = {}) => {
  return (courseSimulationData || []).map((c) => {
    const titlePart = [c.courseCode, c.courseName].filter(Boolean).join(' ').trim();
    const eseMaxVal = Number(c.eseMax || 0);
    const eseMinVal = Number(c.eseMin ?? (eseMaxVal > 0 ? Math.ceil(0.3 * eseMaxVal) : 0));
    const overallMaxVal = Number(c.overallMax || 0);
    const overallMinVal = Number(c.overallMin ?? (overallMaxVal > 0 ? Math.ceil(0.35 * overallMaxVal) : 0));

    const courseNameCell = [
      titlePart,
      `ESE Max Mark - ${formatMaxMarkValue(eseMaxVal)}: Min Mark - ${eseMinVal.toFixed(2)}`,
      `Tot. Mark ${formatMaxMarkValue(overallMaxVal)}: Min Mark - ${overallMinVal.toFixed(2)}`
    ].join('\n');

    const totalRegistered = c.totalStudents || 0;
    const totalPassed = c.rawPassCount || 0;
    const passPct = totalRegistered > 0 ? ((totalPassed / totalRegistered) * 100).toFixed(2) : '0.00';

    const modCounts = [];
    for (let m = 1; m <= 10; m++) {
      modCounts.push(c.passCountAtMod?.[m] ?? totalPassed);
    }

    let remarks = '';
    if (includeHeldRemarks) {
      const heldback = c.heldbackCount || 0;
      const heldMissing = c.heldMissingCount ?? Math.max(0, (c.heldCount || 0) - heldback);
      const parts = [];
      if (heldback > 0) parts.push(`Heldback: ${heldback}`);
      if (heldMissing > 0) parts.push(`Held: ${heldMissing}`);
      remarks = parts.join(', ');
    }

    return {
      courseCode: c.courseCode || '',
      courseName: c.courseName || '',
      courseNameCell,
      totalRegistered,
      totalPassed,
      passPercentage: passPct,
      modCounts,
      absentCount: c.absentCount || 0,
      malpracticeCount: c.malpracticeCount || 0,
      remarks,
      cells: [
        courseNameCell,
        String(totalRegistered),
        String(totalPassed),
        passPct,
        ...modCounts.map(String),
        String(c.absentCount || 0),
        String(c.malpracticeCount || 0),
        remarks
      ]
    };
  });
};

const SEM_ROMAN_MAP = {
  1: 'I',
  2: 'II',
  3: 'III',
  4: 'IV',
  5: 'V',
  6: 'VI',
  7: 'VII',
  8: 'VIII',
  9: 'IX',
  10: 'X'
};

export const extractSemesterRomanFromCourseCode = (courseCode = '') => {
  const cleaned = String(courseCode || '').trim();
  const match = cleaned.match(/^KU0*([1-9]\d?)(?=[A-Za-z])/i) || cleaned.match(/^KU0*([1-9])/i);
  if (!match) return null;
  const semNum = Number(match[1]);
  return SEM_ROMAN_MAP[semNum] ? { semNum, roman: SEM_ROMAN_MAP[semNum] } : null;
};

/**
 * Infers the Statistics Report Semester heading in Roman numerals from uploaded course codes.
 * E.g. KU5DSCBHA301 -> "Statistics Report Semester - V".
 */
export const inferOfficialExamTitle = (courseSimulationData = [], programFilter = 'ALL') => {
  const foundByNum = new Map();
  (courseSimulationData || []).forEach((c) => {
    const parsed = extractSemesterRomanFromCourseCode(c.courseCode);
    if (parsed) foundByNum.set(parsed.semNum, parsed.roman);
  });

  if (foundByNum.size > 0) {
    const sortedRomans = Array.from(foundByNum.entries())
      .sort((a, b) => a[0] - b[0])
      .map(([, roman]) => roman);
    return `Statistics Report Semester - ${sortedRomans.join(', ')}`;
  }

  if (programFilter && programFilter !== 'ALL') {
    return `Statistics Report - ${programFilter}`;
  }
  return 'Statistics Report';
};

export const KANNUR_SUBJECT_NAMES = {
  AAM: 'Aviation and Airport Management',
  AFU: 'Afzal-Ul-Ulama',
  AFZ: 'Afzal-Ul-Ulama',
  AIM: 'Artificial Intelligence and Machine Learning',
  ANT: 'Anthropology',
  ARB: 'Arabic',
  ARS: 'Arabic (Islamic History)',
  BAH: 'BBA Aviation & Hospitality',
  BBA: 'Business Administration',
  BBH: 'BBA Hospital Administration',
  BBL: 'BBA Logistics',
  BCH: 'Biochemistry',
  BDS: 'BCA Data Science',
  BHA: 'Bharatanatyam',
  BIT: 'Biotechnology',
  BND: 'Nutrition and Dietetics',
  BOT: 'Botany',
  BSW: 'Social Work',
  BTC: 'Biotechnology',
  BTM: 'BBA Travel and Tourism Management',
  CAI: 'BCA Artificial Intelligence',
  CAP: 'Computer Application (BCA)',
  CFD: 'Costume and Fashion Designing',
  CHE: 'Chemistry',
  CLS: 'Computational Science',
  CMT: 'Computational Mathematics',
  COM: 'Commerce',
  CSC: 'Computer Science',
  CSY: 'Cyber Security',
  DAS: 'Data Science',
  DEC: 'Development Economics',
  DSL: 'Data Science and Logistics',
  ECO: 'Economics',
  ELE: 'Electronics',
  ENG: 'English',
  EVS: 'Environmental Sciences',
  FHI: 'Functional Hindi',
  FNG: 'Functional English',
  FOR: 'Forestry',
  FTY: 'Food Technology',
  GEL: 'Geology',
  GEO: 'Geography',
  HIN: 'Hindi',
  HIS: 'History',
  HMC: 'Hotel Management and Catering Science',
  HSC: 'Home Science',
  IDF: 'Interior Designing and Furnishing',
  INTERN: 'Internship',
  ISH: 'Arabic and Islamic History',
  JMC: 'Journalism and Multimedia Communication',
  KAN: 'Kannada',
  MAL: 'Malayalam',
  MAT: 'Mathematics',
  MBA: 'Business Administration (Integrated)',
  MBG: 'Microbiology',
  MCA: 'Master of Computer Applications',
  MMD: 'Mathematics for Machine Learning & Data Science',
  MUS: 'Music',
  PCH: 'Polymer Chemistry',
  PED: 'Physical Education',
  PES: 'Physical Education and Sports',
  PHL: 'Philosophy',
  PHY: 'Physics',
  PLS: 'Plant Science',
  POL: 'Political Science',
  PSY: 'Psychology',
  SAN: 'Sanskrit',
  SSE: 'Social Science - Economics',
  SSH: 'Social Science - History',
  STA: 'Statistics',
  TTM: 'Travel and Tourism Management',
  URD: 'Urdu',
  ZCB: 'Life Sciences (Zoology) & Computational Biology',
  ZOO: 'Zoology'
};

/**
 * Extracts the FYUGP/University Subject stem from a course code (e.g. KU5DSCAAM301 -> AAM).
 */
export const extractSubjectFromCourseCode = (courseCode = '', fallbackProgram = '') => {
  const cleaned = String(courseCode || '')
    .trim()
    .toUpperCase()
    .replace(/[\u200B\uFEFF]/g, '')
    .replace(/\([^)]*\)/g, '')
    .replace(/[^A-Z0-9]/g, '');

  let subjectCode = '';
  const stemMatch = cleaned.match(/^(?:KU0*\d*|FY0*\d*)?(?:DSC|DSE|SEC|MDC|VAC|AEC)([A-Z]{2,6})(?:\d|$)/);
  if (stemMatch && stemMatch[1]) {
    subjectCode = stemMatch[1];
  } else {
    const specialMatch = cleaned.match(/^(?:KU0*\d*)?(INTERN|PROJECT|PRJ|DISS)(?:\d|$)/);
    if (specialMatch && specialMatch[1]) {
      subjectCode = specialMatch[1];
    } else {
      const genericMatch = cleaned.match(/^(?:KU0*\d+|[A-Z]{2,4}\d+)([A-Z]{2,6})\d/) || cleaned.match(/(?:^|\d)([A-Z]{2,6})\d+$/);
      if (genericMatch && genericMatch[1]) {
        subjectCode = genericMatch[1];
      }
    }
  }

  if (!subjectCode) subjectCode = 'OTHER';
  const mappedName = KANNUR_SUBJECT_NAMES[subjectCode] || '';
  const cleanProgram = String(fallbackProgram || '').trim();
  const subjectName = mappedName || cleanProgram || subjectCode;
  const displayLabel = subjectName && subjectName !== subjectCode
    ? `${subjectCode} - ${subjectName}`
    : subjectCode;

  return { subjectCode, subjectName, displayLabel };
};

/**
 * Groups course simulation rows by extracted subject code (e.g. AAM, ENG, CSC).
 */
export const groupCoursesBySubject = (courseSimulationData = []) => {
  const map = new Map();
  (courseSimulationData || []).forEach((course) => {
    const info = extractSubjectFromCourseCode(course.courseCode, course.program);
    const code = course.subjectCode || info.subjectCode;
    const name = (course.subjectName && course.subjectName !== code ? course.subjectName : info.subjectName) || code;
    if (!map.has(code)) {
      map.set(code, {
        subjectCode: code,
        subjectName: name,
        displayLabel: name && name !== code ? `${code} - ${name}` : code,
        courses: []
      });
    }
    const entry = map.get(code);
    entry.courses.push(course);
  });

  return Array.from(map.values()).sort((a, b) => a.subjectCode.localeCompare(b.subjectCode));
};


