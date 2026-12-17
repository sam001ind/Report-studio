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

/**
 * Evaluates raw assessment rows OR pre-aggregated ADES result rows into normalized student-course records
 * containing dual pass deficits (30% ESE & 35% Aggregate) ready for +0..+10 moderation simulation.
 */
export const buildSimulationRecordsFromRows = (rows, currentHeaderMap) => {
  if (!rows || rows.length === 0) return [];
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

      const is_malpractice = isMalpracticeValue(rawStatus) || isMalpracticeValue(rawEseOverall) || isMalpracticeValue(rawEseTh) || isMalpracticeValue(rawEsePr);
      const is_absent = !is_malpractice && (isAbsentValue(rawStatus) || isAbsentValue(rawEseOverall) || isAbsentValue(rawEseTh) || isAbsentValue(rawEsePr));

      const isBlank = (v) => v === undefined || v === null || String(v).trim() === '';
      let is_held = rawStatus.includes('held') || String(rawEseOverall || '').trim().toLowerCase() === 'held' || String(rawCourseOverall || '').trim().toLowerCase() === 'held';
      if (!is_held && !is_malpractice && !is_absent && prof) {
        if ((prof.requiresEsePr && isBlank(rawEsePr)) || (prof.requiresEseTh && isBlank(rawEseTh)) || (prof.requiresCePr && isBlank(rawCePr)) || (prof.requiresCeTh && isBlank(rawCeTh))) {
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
        identifiers: { faculty, program, seat, prn, code, name },
        has_ese_th,
        has_ese_pr,
        is_pr_only,
        is_absent,
        is_malpractice,
        is_held,
        is_heldback: rawStatus.includes('heldback'),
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
      groups.set(groupKey, { identifiers: { faculty, program, seat, prn, code, name }, components: {} });
    } else if (name && name.length > groups.get(groupKey).identifiers.name.length) {
      groups.get(groupKey).identifiers.name = name;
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

    let is_malpractice = false;
    let is_absent = false;
    Object.values(components).forEach((comp) => {
      if (isMalpracticeValue(comp.rawMarksVal)) is_malpractice = true;
      else if (isAbsentValue(comp.rawMarksVal)) is_absent = true;
    });
    if (is_malpractice) is_absent = false;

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
      identifiers,
      has_ese_th,
      has_ese_pr,
      is_pr_only,
      is_absent,
      is_malpractice,
      is_held,
      is_heldback: false,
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
      map.set(norm, {
        normCode: norm,
        courseCode: code,
        courseName: name,
        faculty: faculty || '',
        program: program || '',
        hasEseTh: rec.has_ese_th ?? !rec.has_ese_pr,
        hasEsePr: rec.has_ese_pr ?? false,
        isPrOnly: rec.is_pr_only ?? false,
        isEligible: (rec.has_ese_th ?? !rec.has_ese_pr) || (rec.is_pr_only && allowPrOnlyModeration),
        totalStudents: 0,
        heldCount: 0,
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
    item.totalStudents++;

    if (rec.is_heldback && rec.is_held) {
      item.heldbackCount++;
      item.heldCount++;
      return;
    }
    if (rec.is_heldback) item.heldbackCount++;
    if (rec.is_held) {
      item.heldCount++;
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
  let rawEsePass = 0;
  let rawOverallPass = 0;
  let rawPass = 0;
  const modPass = Array(11).fill(0);

  filteredCourses.forEach((c) => {
    totalStudents += c.totalStudents;
    totalAbsent += c.absentCount || 0;
    totalMalpractice += c.malpracticeCount || 0;
    totalHeldback += c.heldbackCount || 0;
    totalHeld += c.heldCount || 0;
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
    const heldMissing = Math.max(0, (c.heldCount || 0) - heldback);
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
    Math.max(0, totals.totalHeld - totals.totalHeldback),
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
