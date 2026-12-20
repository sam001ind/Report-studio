/**
 * Kannur University FYUGP Credit, Degree Exit (3-Year / 4-Year) & 4th-Year Progression Audit Engine
 *
 * Implements:
 * - 3-Year UG Degree Exit (After Semester 6): 133 cr min (max extra 180 cr)
 *   - General Foundation (39 cr / 13 courses @ 3 cr): AEC (12), MDC (9 incl. 1 KKS), VAC (9), SEC (9)
 *   - Internship (2 cr, 50 marks, mandatory by end of Sem 5, e.g. KU5INTERN301 / KUSINTERN301)
 *   - Discipline-Specific Pathway (92 cr / 23 courses @ 4 cr):
 *     Single Major, Major with Minor / Vocational Minor, Major with Multiple Disciplines,
 *     Double Major (68 + 54), Multidisciplinary / Interdisciplinary (94 cr incl. internship)
 * - 4-Year UG Degree Exit (After Semester 8): 177 cr min (133 Sem 1-6 + 44 Sem 7-8; max extra 240 cr),
 *   8-year max duration from admission, Fast-track exit in N-1 (7) semesters.
 * - 4th-Year Entry Conditions (Progression to Semester 7):
 *   A. 4-Year UG Honours: Clause 10.3.1 (133 cr Sem 1-6) + Clause 14.4 Double Major restriction
 *      (choose Major A or Major B; if Major B, +14 cr at Level 300-399 in Major B during 4th year).
 *   B. 4-Year UG Honours with Research: 133 cr + Clause 3.10 (>=75% / CGPA >= 7.5 across Sem 1-6)
 *      + Clause 3.9 (Research dept / >=2 PhD faculty) + Clause 3.11 (PhD mentor).
 */

import { KANNUR_SUBJECT_NAMES } from './adesSimulationHelpers.js';
import { getActiveSubjectCodeMap } from '../data/subjectIdentificationData.js';
import {
  DEFAULT_BASE_RULES,
  DEFAULT_KKS_CONFIG,
  getActiveFyugpRulesConfig,
  resolveStreamRules,
  sanitizeFyugpRulesConfig
} from '../data/fyugpRulesConfig.js';

export const FYUGP_RULES = DEFAULT_BASE_RULES;

const FOUNDATION_CATS = new Set(['AEC', 'MDC', 'VAC', 'SEC']);

// KU-FYUGP Regulations 2024 Clauses 14.8.1 & 14.8.3:
// MDC 3 (Kerala Knowledge System) in Semester III is offered by Language disciplines
export const KKS_LANGUAGE_SUBJECT_CODES = new Set(DEFAULT_KKS_CONFIG.languageSubjectCodes);

const escapeRegexLiteral = (str = '') => String(str || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

const matchStreamKeyword = (text = '', keyword = '') => {
  const kw = String(keyword || '').trim();
  if (!kw) return false;
  const isSimpleAsciiToken = /^[A-Za-z0-9]+$/.test(kw);
  if (isSimpleAsciiToken) {
    const re = new RegExp(`(?:^|[-_\\s(/])${escapeRegexLiteral(kw)}(?:$|[-_\\s)/])`, 'i');
    return re.test(text);
  }
  return text.toUpperCase().includes(kw.toUpperCase());
};

const parseSemesterNumberFromText = (text = '') => {
  const s = String(text || '').toUpperCase();
  const romanMatch = s.match(/SEMESTER\s*[-:]?\s*(VIII|VII|VI|IV|V|III|II|I)\b/);
  if (romanMatch) {
    const map = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6, VII: 7, VIII: 8 };
    return map[romanMatch[1]] || 0;
  }
  const numMatch = s.match(/SEM(?:ESTER)?\s*[-:]?\s*([1-8])\b/);
  if (numMatch) return parseInt(numMatch[1], 10) || 0;
  return 0;
};

export const resolveKannurSubjectName = (subjectCode = '', customSubjectMap = null) => {
  const code = String(subjectCode || '').trim().toUpperCase();
  if (!code || code === '-' || code === 'GEN') return '';
  if (customSubjectMap && customSubjectMap[code]) return customSubjectMap[code];
  const liveMap = getActiveSubjectCodeMap();
  return liveMap[code] || KANNUR_SUBJECT_NAMES[code] || '';
};

export const formatKannurSubjectLabel = (subjectCode = '', customSubjectMap = null) => {
  const code = String(subjectCode || '').trim().toUpperCase();
  if (!code || code === '-') return '-';
  const name = resolveKannurSubjectName(code, customSubjectMap);
  return name ? `${code} - ${name}` : code;
};

const SEAT_MODE_LABELS = {
  R: 'Regular',
  S: 'Supplementary / SLL',
  P: 'Private',
  I: 'Improvement',
  L: 'Lateral'
};

/**
 * Decodes a Kannur University Seat Number such as "SS24BOTR010":
 * - SS  -> College Code (resolved via College Email Directory / Master)
 * - 24  -> Admission Year (2024)
 * - BOT -> Programme / Subject Code (resolved via Subject Identification Master -> Botany)
 * - R   -> Mode (Regular)
 * - 010 -> Serial / Roll Number
 */
export const parseSeatNumber = (seatNumber = '', collegeMap = null, customSubjectMap = null) => {
  const raw = String(seatNumber || '').trim().toUpperCase().replace(/\s+/g, '');
  if (!raw) return null;

  const fullMatch = raw.match(/^([A-Z]{2,4})(\d{2})([A-Z]{2,5})([A-Z])(\d{2,5})$/);
  const shortMatch = !fullMatch ? raw.match(/^([A-Z]{2,4})(\d{2})([A-Z]{2,5})(\d{2,5})$/) : null;

  if (!fullMatch && !shortMatch) {
    return {
      raw,
      parsed: false,
      collegeCode: '',
      collegeName: '',
      collegeLabel: '',
      admissionYear: null,
      programmeCode: '',
      programmeName: '',
      programmeLabel: '',
      modeCode: '',
      modeLabel: '',
      rollNo: ''
    };
  }

  const collegeCode = fullMatch ? fullMatch[1] : shortMatch[1];
  const yrTwo = parseInt(fullMatch ? fullMatch[2] : shortMatch[2], 10);
  const admissionYear = Number.isFinite(yrTwo) ? 2000 + yrTwo : null;
  const programmeCode = fullMatch ? fullMatch[3] : shortMatch[3];
  const modeCode = fullMatch ? fullMatch[4] : '';
  const rollNo = fullMatch ? fullMatch[5] : shortMatch[4];

  const collegeName =
    (collegeMap && (collegeMap[collegeCode] || collegeMap[collegeCode.toLowerCase()])) || '';
  const collegeLabel = collegeName ? `${collegeCode} – ${collegeName}` : collegeCode;
  const programmeName = resolveKannurSubjectName(programmeCode, customSubjectMap);
  const programmeLabel = formatKannurSubjectLabel(programmeCode, customSubjectMap);

  return {
    raw,
    parsed: true,
    collegeCode,
    collegeName,
    collegeLabel,
    admissionYear,
    programmeCode,
    programmeName,
    programmeLabel,
    modeCode,
    modeLabel: SEAT_MODE_LABELS[modeCode] || modeCode,
    rollNo
  };
};

/**
 * Analyzes a student's chronological seat numbers across Programme Terms to detect:
 * - Current & initial College (decoded from Seat Number prefix + College Email Directory)
 * - College Transfers (different College Codes across terms)
 * - Programme Changes (different Subject/Programme codes in Seat Numbers across terms)
 */
export const analyzeStudentTransfers = (student = {}, collegeMap = null, customSubjectMap = null) => {
  const seatTimeline = [];
  const seenSeatKeys = new Set();

  const terms = Array.isArray(student.termsBreakdown) ? student.termsBreakdown : [];
  for (let i = 0; i < terms.length; i++) {
    const tb = terms[i];
    const tbSeats = Array.isArray(tb.seatNumbers) ? tb.seatNumbers : [];
    for (let j = 0; j < tbSeats.length; j++) {
      const sRaw = String(tbSeats[j] || '').trim().toUpperCase();
      if (!sRaw) continue;
      const key = `${sRaw}||${tb.semesterBadge || ''}`;
      if (seenSeatKeys.has(key)) continue;
      seenSeatKeys.add(key);
      const parsed = parseSeatNumber(sRaw, collegeMap, customSubjectMap);
      if (parsed) {
        seatTimeline.push({
          ...parsed,
          semesterBadge: tb.semesterBadge || '',
          programTermName: tb.programTermName || ''
        });
      }
    }
  }

  // Fallback to student.seatNumbers if termsBreakdown did not populate seatNumbers
  if (seatTimeline.length === 0) {
    const fallbackSeats = Array.isArray(student.seatNumbers)
      ? student.seatNumbers
      : (student.seatNumber ? [student.seatNumber] : []);
    for (let i = 0; i < fallbackSeats.length; i++) {
      const parsed = parseSeatNumber(fallbackSeats[i], collegeMap, customSubjectMap);
      if (parsed) {
        seatTimeline.push({ ...parsed, semesterBadge: '', programTermName: '' });
      }
    }
  }

  // Collapse consecutive identical seats for clean display while keeping earliest/latest semester context
  const distinctSeats = [];
  const seenSeatRaw = new Set();
  for (let i = 0; i < seatTimeline.length; i++) {
    const item = seatTimeline[i];
    if (seenSeatRaw.has(item.raw)) continue;
    seenSeatRaw.add(item.raw);
    distinctSeats.push(item);
  }

  const collegeMapOrdered = new Map();
  const progMapOrdered = new Map();
  let admissionYearFromSeat = null;

  for (let i = 0; i < distinctSeats.length; i++) {
    const item = distinctSeats[i];
    if (!item.parsed) continue;
    if (!admissionYearFromSeat && item.admissionYear) {
      admissionYearFromSeat = item.admissionYear;
    }
    if (item.collegeCode && !collegeMapOrdered.has(item.collegeCode)) {
      collegeMapOrdered.set(item.collegeCode, {
        code: item.collegeCode,
        name: item.collegeName,
        label: item.collegeLabel
      });
    }
    if (item.programmeCode && !progMapOrdered.has(item.programmeCode)) {
      progMapOrdered.set(item.programmeCode, {
        code: item.programmeCode,
        name: item.programmeName,
        label: item.programmeLabel
      });
    }
  }

  const distinctColleges = Array.from(collegeMapOrdered.values());
  const distinctSeatProgrammes = Array.from(progMapOrdered.values());
  const parsedSeats = distinctSeats.filter((s) => s.parsed);
  const initialSeat = parsedSeats[0] || distinctSeats[0] || null;
  const currentSeat = parsedSeats[parsedSeats.length - 1] || distinctSeats[distinctSeats.length - 1] || null;

  const hasCollegeTransfer = distinctColleges.length >= 2;
  const hasProgrammeChange = distinctSeatProgrammes.length >= 2;
  const hasAnyTransfer = hasCollegeTransfer || hasProgrammeChange;

  const collegeTransferPath = hasCollegeTransfer
    ? distinctColleges.map((c) => (c.name ? `${c.code} (${c.name})` : c.code)).join(' → ')
    : '';
  const programmeChangePath = hasProgrammeChange
    ? distinctSeatProgrammes.map((p) => (p.name ? `${p.code} (${p.name})` : p.code)).join(' → ')
    : '';

  return {
    seatTimeline,
    distinctSeats,
    initialSeat,
    currentSeat,
    currentCollegeCode: currentSeat?.collegeCode || '',
    currentCollegeName: currentSeat?.collegeName || '',
    currentCollegeLabel: currentSeat?.collegeLabel || '',
    currentSeatProgrammeCode: currentSeat?.programmeCode || '',
    currentSeatProgrammeLabel: currentSeat?.programmeLabel || '',
    admissionYearFromSeat,
    distinctColleges,
    distinctSeatProgrammes,
    hasCollegeTransfer,
    collegeTransferPath,
    hasProgrammeChange,
    programmeChangePath,
    hasAnyTransfer
  };
};

/**
 * Detects Kannur University Programme Stream (FYUGP, FYIMP, SLL, or Other)
 * and optional scheme/admission year directly from the Program Term Name string.
 * Examples:
 * - "Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2024-Botany-BSc Year I SEMESTER I" -> FYUGP (2024)
 * - "Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-..." -> FYIMP (2025)
 * - "Bachelor of Arts in History(with Credits)-SLL-2024-History-BA Year I SEMESTER I" -> SLL (2024)
 */
export const detectProgrammeStream = (programTermName = '', rulesConfig = null) => {
  const text = String(programTermName || '').trim();
  if (!text) {
    return { tag: 'Other', tags: [], admissionYearFromTerm: null };
  }

  const cfg = rulesConfig ? sanitizeFyugpRulesConfig(rulesConfig) : getActiveFyugpRulesConfig();
  const activeStreams = (Array.isArray(cfg?.streams) ? cfg.streams : []).filter((s) => s && s.enabled !== false);
  const tags = [];

  for (let i = 0; i < activeStreams.length; i++) {
    const stream = activeStreams[i];
    const kws = Array.isArray(stream.keywords) && stream.keywords.length > 0 ? stream.keywords : [stream.id];
    const matched = kws.some((kw) => matchStreamKeyword(text, kw));
    if (matched) {
      tags.push(stream.id);
    }
  }

  // Primary stream follows configured priority order (default: SLL > FYIMP > FYUGP > Other)
  const tag = tags.length > 0 ? tags[0] : 'Other';

  const yearTokens = Array.from(new Set([...activeStreams.map((s) => escapeRegexLiteral(s.id)), 'REGULAR', 'PRIVATE']));
  const yearRe = new RegExp(`(?:${yearTokens.join('|')})\\s*[-_ ]\\s*(20[1-3]\\d)\\b`, 'i');
  const yearMatch = text.match(yearRe) || text.match(/-(20[1-3]\d)-/);
  const admissionYearFromTerm = yearMatch ? parseInt(yearMatch[1], 10) : null;

  return { tag, tags, admissionYearFromTerm };
};

/**
 * Detects a student's primary programme stream tag across all their uploaded Programme Terms.
 * Uses the latest chronological term for the primary tag while preserving all distinct tags.
 */
export const detectStudentProgrammeStream = (programTerms = [], rulesConfig = null) => {
  const list = Array.isArray(programTerms) ? programTerms : [];
  const tagSet = new Set();
  let primaryTag = 'Other';
  let admissionYearFromTerm = null;

  for (let i = 0; i < list.length; i++) {
    const res = detectProgrammeStream(list[i], rulesConfig);
    if (res.tag !== 'Other') {
      primaryTag = res.tag;
    }
    for (let j = 0; j < res.tags.length; j++) {
      tagSet.add(res.tags[j]);
    }
    if (!admissionYearFromTerm && res.admissionYearFromTerm) {
      admissionYearFromTerm = res.admissionYearFromTerm;
    }
  }

  return {
    primaryTag,
    tags: Array.from(tagSet),
    admissionYearFromTerm
  };
};

/**
 * Classifies a Kannur University FYUGP course into category, discipline/subject code,
 * full subject name, level (100/200/300/400), semester number, KKS flag, and standard credit value.
 * Supports both single-digit and zero-padded semesters (e.g. KU1DSCBOT101, KU01DSCBOT101).
 */
export const normalizeFyugpCourseCode = (code = '') =>
  String(code || '')
    .trim()
    .toUpperCase()
    .replace(/\s+/g, '')
    .replace(/[#:,;]+$/g, '');

/**
 * Classifies a Kannur University FYUGP course into category, discipline/subject code,
 * full subject name, level (100/200/300/400), semester number, KKS flag, and standard credit value.
 * Supports single-digit/zero-padded semesters, stray spaces/punctuation, digit sub-codes (KU1AEC2ENG101),
 * trailing markers ((C)/C), and autonomous 2-letter prefixes (NG3MDCENG201).
 */
export const classifyFyugpCourse = (course = {}, customSubjectMap = null, rulesConfig = null, streamTag = '') => {
  const code = String(course.courseCode || '').trim().toUpperCase();
  const compactCode = normalizeFyugpCourseCode(code);
  const name = String(course.courseName || '').trim();
  const nameUpper = name.toUpperCase();
  const termName = String(course.programTermName || '');
  const termSem = parseSemesterNumberFromText(termName);
  const cfg = rulesConfig ? sanitizeFyugpRulesConfig(rulesConfig) : getActiveFyugpRulesConfig();
  const effectiveStreamTag = streamTag || detectProgrammeStream(termName, cfg).tag;
  const rules = resolveStreamRules(cfg, effectiveStreamTag);
  const kksCfg = cfg.kks || DEFAULT_KKS_CONFIG;

  // 1. Internship detection (e.g. KU5INTERN301, KUSINTERN301, KU4INTHMC201, or course name INTERNSHIP)
  const isInternship =
    /^KU0*[1-8S]INT(?:ERN)?\d*/.test(compactCode) ||
    /INTERN/.test(compactCode) ||
    /\bINTERNSHIP\b/.test(nameUpper);

  if (isInternship) {
    const semDigit = compactCode.match(/^KU0*([1-8])/);
    const codeSem = semDigit ? parseInt(semDigit[1], 10) : 0;
    const semester = termSem || codeSem || 5;
    const lvlMatch = compactCode.match(/(\d{3})$/);
    return {
      category: 'INT',
      group: 'internship',
      subjectCode: 'INTERN',
      subjectName: 'Internship',
      subjectLabel: 'INTERN - Internship',
      semester,
      level: lvlMatch ? parseInt(lvlMatch[1], 10) : 301,
      credits: rules.INTERNSHIP_CREDITS,
      isKks: false,
      isInternship: true,
      isFoundation: false,
      isDiscipline: false,
      isDscOrDse: false,
      isLevel300Plus: true,
      isLevel300To399: true
    };
  }

  // 2. Standard Kannur FYUGP pattern (handles stray spaces, trailing punctuation, digit sub-codes, and (C)/C suffixes)
  const stdMatch = compactCode.match(/^(?:KU|[A-Z]{2})0*([1-8S])(AEC|MDC|VAC|SEC|DSC|DSE|CAP|PRO|RES|PRJ|DIS)\d?([A-Z]{2,4})(\d{3})/);
  let codeSem = 0;
  let category;
  let subjectCode;
  let level;

  if (stdMatch) {
    codeSem = stdMatch[1] === 'S' ? 0 : parseInt(stdMatch[1], 10);
    category = stdMatch[2];
    subjectCode = stdMatch[3];
    level = parseInt(stdMatch[4], 10);
  } else {
    const catFallback = compactCode.match(/(AEC|MDC|VAC|SEC|DSC|DSE|CAP|PRO|RES|PRJ|DIS)/);
    category = catFallback ? catFallback[1] : 'DSC';
    const subjFallback = compactCode.match(/(?:AEC|MDC|VAC|SEC|DSC|DSE|CAP|PRO|RES|PRJ|DIS)\d?([A-Z]{2,4})/);
    let rawSubj = subjFallback ? subjFallback[1] : 'GEN';
    // Strip trailing repeated placeholder letters from real codes like KU007VACMBGXXXXXXX / KU5VACCSCWWWW
    if (/(?:X{2,}|W{2,})$/.test(compactCode) && rawSubj.length === 4 && (rawSubj.endsWith('X') || rawSubj.endsWith('W'))) {
      rawSubj = rawSubj.slice(0, 3);
    }
    subjectCode = rawSubj;
    const lvlFallback = compactCode.match(/(\d{3})(?:\([A-Z]\)|[A-Z])?$/);
    level = lvlFallback ? parseInt(lvlFallback[1], 10) : 100;
  }

  // Authoritative semester prefers explicit Program Term Name (prevents placeholder codes like KU007VACMBGXXXXXXX landing in Sem 7)
  const semester = termSem || codeSem || 0;

  const isFoundation = FOUNDATION_CATS.has(category);
  const isDscOrDse = category === 'DSC' || category === 'DSE';
  const normalizedCode = compactCode.replace(/[^A-Z0-9]/g, '');
  const isExplicitKksCode =
    Array.isArray(kksCfg.explicitCourseCodes) && kksCfg.explicitCourseCodes.includes(normalizedCode);
  const hasKeralaTitle =
    Array.isArray(kksCfg.titleKeywords) &&
    kksCfg.titleKeywords.some((kw) => kw && nameUpper.includes(String(kw).toUpperCase()));
  const kksLangSet = new Set(Array.isArray(kksCfg.languageSubjectCodes) ? kksCfg.languageSubjectCodes : []);
  const targetKksSem = Number(kksCfg.semesterNumber || 0);
  const isSem3LanguageMdc =
    category === 'MDC' && targetKksSem > 0 && semester === targetKksSem && kksLangSet.has(subjectCode);
  const isKks =
    isExplicitKksCode ||
    (category === 'MDC' &&
      (subjectCode === 'KKS' ||
        /KKS/.test(code) ||
        hasKeralaTitle ||
        isSem3LanguageMdc));
  const kksReason = !isKks
    ? ''
    : isExplicitKksCode
      ? 'Approved KKS course code list'
      : isSem3LanguageMdc
        ? `Cl. 14.8.1/14.8.3 Sem ${targetKksSem} Language MDC 3 (KS)`
        : hasKeralaTitle
          ? 'Cl. 3.21 Kerala-specific MDC (KS)'
          : 'KKS MDC';

  // Configurable credit assignment: Foundation (AEC/MDC/VAC/SEC) default 3 cr; Discipline/Capstone/Research default 4 cr
  const credits = isFoundation ? rules.FOUNDATION_COURSE_CREDITS : rules.DISCIPLINE_COURSE_CREDITS;
  const subjectName = resolveKannurSubjectName(subjectCode, customSubjectMap);
  const subjectLabel = formatKannurSubjectLabel(subjectCode, customSubjectMap);

  return {
    category,
    group: isFoundation ? 'foundation' : 'discipline',
    subjectCode,
    subjectName,
    subjectLabel,
    semester,
    level,
    credits,
    isKks,
    kksReason,
    isInternship: false,
    isFoundation,
    isDiscipline: !isFoundation,
    isDscOrDse,
    isLevel300Plus: level >= 300,
    isLevel300To399: level >= 300 && level <= 399
  };
};

const parseNumericVal = (v) => {
  if (v === null || v === undefined || v === '') return NaN;
  const n = Number(String(v).trim());
  return Number.isFinite(n) && n >= 0 ? n : NaN;
};

/**
 * Estimates obtained & max marks for a course across its distinct assessment components (CE/ESE, TH/PR).
 */
const computeCourseMarksSummary = (course, classified, rules = DEFAULT_BASE_RULES) => {
  const entries = Array.isArray(course.entries) ? course.entries : [];
  if (entries.length === 0) return { obtained: 0, max: 0, hasMarks: false };

  const compMap = new Map();
  for (let i = 0; i < entries.length; i++) {
    const en = entries[i];
    const compKey = `${(en.teachingLearningMethod || '').toUpperCase()}|${(en.assessmentType || '').toUpperCase()}|${(en.assessmentMethod || '').toUpperCase()}`;
    const markVal = parseNumericVal(en.marks);
    const amMax = parseNumericVal(en.amMaxMarks);
    const atMax = parseNumericVal(en.atMaxMarks);
    const maxVal = Number.isFinite(atMax) && atMax > 0
      ? atMax
      : (Number.isFinite(amMax) && amMax > 0 ? amMax : (classified.isInternship ? rules.INTERNSHIP_MAX_MARKS : NaN));

    if (!Number.isFinite(markVal)) continue;
    compMap.set(compKey, {
      obtained: markVal,
      max: Number.isFinite(maxVal) ? maxVal : 0
    });
  }

  let obtained = 0;
  let max = 0;
  for (const c of compMap.values()) {
    obtained += c.obtained;
    max += c.max;
  }

  return { obtained, max, hasMarks: max > 0 };
};

const inferAdmissionYearFromPrn = (prn = '') => {
  const m = String(prn || '').trim().match(/^(20[1-3]\d)/);
  return m ? parseInt(m[1], 10) : null;
};

/**
 * Evaluates a single aggregated student object against Kannur University FYUGP
 * 3-Year Exit, 4-Year Exit, 4-Year Honours Entry (Clauses 10.3.1 & 14.4),
 * and 4-Year Honours with Research Entry (Clauses 3.9, 3.10, 3.11).
 */
export const evaluateStudentFyugpEligibility = (
  student = {},
  customSubjectMap = null,
  customCollegeMap = null,
  rulesConfig = null
) => {
  const courses = Array.isArray(student.courses) ? student.courses : [];
  const cfg = rulesConfig ? sanitizeFyugpRulesConfig(rulesConfig) : getActiveFyugpRulesConfig();
  const termNames = Array.isArray(student.programTerms) && student.programTerms.length > 0
    ? student.programTerms
    : courses.map((c) => c.programTermName).filter(Boolean);
  const streamInfo = detectStudentProgrammeStream(termNames, cfg);
  const rules = resolveStreamRules(cfg, streamInfo.primaryTag);
  const seenCourseCodes = new Set();

  const foundationCredits = { AEC: 0, MDC: 0, VAC: 0, SEC: 0 };
  const foundationCounts = { AEC: 0, MDC: 0, VAC: 0, SEC: 0 };
  let hasKks = false;
  const kksCourses = [];
  let internshipCredits = 0;
  let internshipCompletedBySem5 = false;
  let internshipCount = 0;

  let sem1to6Credits = 0;
  let sem7to8Credits = 0;
  let totalCredits = 0;
  let totalDisciplineCredits = 0;
  let totalDisciplineCourses = 0;

  let sem1to6Obtained = 0;
  let sem1to6Max = 0;
  const semestersPresent = new Set();

  // Discipline breakdown (DSC/DSE/etc. grouped by 3-letter subjectCode)
  const discMap = new Map();

  for (let i = 0; i < courses.length; i++) {
    const course = courses[i];
    const cleanCode = normalizeFyugpCourseCode(course.courseCode);
    // A student can only earn credits for a given normalized courseCode once (prevents double-counting supplementary/transfer/punctuation repeats)
    const dedupeKey = cleanCode
      ? `CODE:${cleanCode}`
      : `NAME:${String(course.courseName || '').trim().toUpperCase()}||${String(course.programTermName || '').trim().toUpperCase()}`;
    if (seenCourseCodes.has(dedupeKey)) continue;
    seenCourseCodes.add(dedupeKey);

    const info = classifyFyugpCourse(course, customSubjectMap, cfg, streamInfo.primaryTag);
    if (info.semester > 0) semestersPresent.add(info.semester);

    totalCredits += info.credits;
    if (info.semester >= 7) {
      sem7to8Credits += info.credits;
    } else {
      sem1to6Credits += info.credits;
    }

    const markInfo = computeCourseMarksSummary(course, info, rules);
    if (markInfo.hasMarks && info.semester <= 6) {
      sem1to6Obtained += markInfo.obtained;
      sem1to6Max += markInfo.max;
    }

    if (info.isInternship) {
      internshipCredits += info.credits;
      internshipCount += 1;
      if (info.semester === 0 || info.semester <= 5) {
        internshipCompletedBySem5 = true;
      }
      continue;
    }

    if (info.isFoundation) {
      foundationCredits[info.category] = (foundationCredits[info.category] || 0) + info.credits;
      foundationCounts[info.category] = (foundationCounts[info.category] || 0) + 1;
      if (info.isKks) {
        hasKks = true;
        kksCourses.push({
          courseCode: course.courseCode || '',
          courseName: course.courseName || '',
          reason: info.kksReason || 'MDC 3 (KS)'
        });
      }
      continue;
    }

    totalDisciplineCredits += info.credits;
    totalDisciplineCourses += 1;
    let dRec = discMap.get(info.subjectCode);
    if (!dRec) {
      dRec = {
        subjectCode: info.subjectCode,
        subjectName: info.subjectName,
        subjectLabel: info.subjectLabel,
        credits: 0,
        coursesCount: 0,
        dscCount: 0,
        dseCount: 0,
        level300PlusCount: 0,
        level300To399Credits: 0,
        semesters: new Set()
      };
      discMap.set(info.subjectCode, dRec);
    }
    dRec.credits += info.credits;
    dRec.coursesCount += 1;
    if (info.category === 'DSC') dRec.dscCount += 1;
    if (info.category === 'DSE') dRec.dseCount += 1;
    if (info.isLevel300Plus) dRec.level300PlusCount += 1;
    if (info.isLevel300To399) dRec.level300To399Credits += info.credits;
    if (info.semester > 0) dRec.semesters.add(info.semester);
  }

  const foundationTotal =
    foundationCredits.AEC + foundationCredits.MDC + foundationCredits.VAC + foundationCredits.SEC;

  const disciplines = Array.from(discMap.values())
    .map((d) => ({
      ...d,
      semesters: Array.from(d.semesters).sort((a, b) => a - b),
      role: 'Other Discipline'
    }))
    .sort(
      (a, b) =>
        b.credits - a.credits ||
        b.dscCount - a.dscCount ||
        b.level300PlusCount - a.level300PlusCount ||
        a.subjectCode.localeCompare(b.subjectCode)
    );

  const emptyDisc = {
    subjectCode: '-',
    subjectName: '',
    subjectLabel: '-',
    credits: 0,
    coursesCount: 0,
    dscCount: 0,
    dseCount: 0,
    level300PlusCount: 0,
    level300To399Credits: 0,
    semesters: [],
    role: ''
  };
  const majorA = disciplines[0] || emptyDisc;
  const majorB = disciplines[1] || emptyDisc;
  const thirdDisc = disciplines[2] || emptyDisc;
  const otherDisciplinesCredits = Math.max(0, totalDisciplineCredits - majorA.credits);

  // Evaluate 5 Official 3-Year Discipline Pathways (using active configurable rules)
  const hasMinDisciplineTotal = totalDisciplineCredits >= rules.DISCIPLINE_3YR_MIN_CREDITS;
  const pathways = {
    singleMajor: {
      label: 'Single Major',
      met:
        hasMinDisciplineTotal &&
        majorA.credits >= rules.MAJOR_MIN_CREDITS &&
        majorA.level300PlusCount >= rules.MAJOR_LEVEL_300_PLUS_MIN_COURSES &&
        otherDisciplinesCredits >= rules.SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS,
      detail: `Major (${majorA.subjectCode}): ${majorA.credits}/${rules.MAJOR_MIN_CREDITS} cr, L300+: ${majorA.level300PlusCount}/${rules.MAJOR_LEVEL_300_PLUS_MIN_COURSES}, Other: ${otherDisciplinesCredits}/${rules.SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS} cr`
    },
    majorWithMinor: {
      label: 'Major with Minor / Vocational Minor',
      met:
        hasMinDisciplineTotal &&
        majorA.credits >= rules.MAJOR_MIN_CREDITS &&
        majorB.credits >= rules.MINOR_MIN_CREDITS,
      detail: `Major (${majorA.subjectCode}): ${majorA.credits}/${rules.MAJOR_MIN_CREDITS} cr + Minor (${majorB.subjectCode}): ${majorB.credits}/${rules.MINOR_MIN_CREDITS} cr`
    },
    majorWithMultipleDisciplines: {
      label: 'Major with Multiple Disciplines',
      met:
        hasMinDisciplineTotal &&
        majorA.credits >= rules.MAJOR_MIN_CREDITS &&
        majorB.credits >= rules.MULTI_DISC_EACH_MINOR_CREDITS &&
        thirdDisc.credits >= rules.MULTI_DISC_EACH_MINOR_CREDITS,
      detail: `Major (${majorA.subjectCode}): ${majorA.credits}/${rules.MAJOR_MIN_CREDITS} cr + 2 Disciplines (${majorB.subjectCode}: ${majorB.credits}/${rules.MULTI_DISC_EACH_MINOR_CREDITS}, ${thirdDisc.subjectCode}: ${thirdDisc.credits}/${rules.MULTI_DISC_EACH_MINOR_CREDITS})`
    },
    doubleMajor: {
      label: 'Double Major',
      met:
        hasMinDisciplineTotal &&
        majorA.credits >= rules.MAJOR_MIN_CREDITS &&
        majorB.credits >= rules.DOUBLE_MAJOR_B_MIN_CREDITS,
      detail: `Major A (${majorA.subjectCode}): ${majorA.credits}/${rules.MAJOR_MIN_CREDITS} cr + Major B (${majorB.subjectCode}): ${majorB.credits}/${rules.DOUBLE_MAJOR_B_MIN_CREDITS} cr`
    },
    multidisciplinary: {
      label: 'Multidisciplinary / Interdisciplinary',
      met:
        totalDisciplineCredits + internshipCredits >= rules.MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP &&
        disciplines.length >= 2,
      detail: `Combined Discipline + Internship: ${totalDisciplineCredits + internshipCredits}/${rules.MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP} cr across ${disciplines.length} discipline(s)`
    }
  };

  const matchedPathways = Object.values(pathways)
    .filter((p) => p.met)
    .map((p) => p.label);

  let currentPathwayKey = 'none';
  let detectedPathway = 'In Progress';
  const isPathwayCompleted = matchedPathways.length > 0;

  if (pathways.doubleMajor.met) {
    currentPathwayKey = 'doubleMajor';
    detectedPathway = pathways.doubleMajor.label;
  } else if (pathways.majorWithMultipleDisciplines.met) {
    currentPathwayKey = 'majorWithMultipleDisciplines';
    detectedPathway = pathways.majorWithMultipleDisciplines.label;
  } else if (pathways.majorWithMinor.met) {
    currentPathwayKey = 'majorWithMinor';
    detectedPathway = pathways.majorWithMinor.label;
  } else if (pathways.singleMajor.met) {
    currentPathwayKey = 'singleMajor';
    detectedPathway = pathways.singleMajor.label;
  } else if (pathways.multidisciplinary.met) {
    currentPathwayKey = 'multidisciplinary';
    detectedPathway = pathways.multidisciplinary.label;
  } else if (majorA.credits > 0) {
    // Classify current in-progress pathway for Sem 1-5 students based on configured DSC/DSE thresholds
    const termCombined = (Array.isArray(student.programTerms) ? student.programTerms.join(' ') : '').toUpperCase();
    const isExplicitMultidiscTerm = /MULTIDISCIPLINARY|INTERDISCIPLINARY/.test(termCombined);
    const isBalancedMultiDisc =
      disciplines.length >= 3 &&
      majorA.credits - majorB.credits <= rules.IN_PROGRESS_BALANCED_MULTIDISC_MAX_GAP &&
      majorB.credits - thirdDisc.credits <= rules.IN_PROGRESS_BALANCED_MULTIDISC_MAX_GAP;

    if (isExplicitMultidiscTerm || isBalancedMultiDisc) {
      currentPathwayKey = 'multidisciplinary';
      detectedPathway = 'Multidisciplinary / Interdisciplinary (In Progress)';
    } else if (
      majorB.credits >= rules.IN_PROGRESS_DOUBLE_MAJOR_MIN_B ||
      (majorB.credits >= rules.IN_PROGRESS_DOUBLE_MAJOR_RATIO_MIN_B &&
        majorB.credits >= majorA.credits * rules.IN_PROGRESS_DOUBLE_MAJOR_RATIO)
    ) {
      currentPathwayKey = 'doubleMajor';
      detectedPathway = 'Double Major (In Progress)';
    } else if (
      disciplines.length >= 3 &&
      majorB.credits >= rules.IN_PROGRESS_MULTI_DISC_MIN_EACH_MINOR &&
      thirdDisc.credits >= rules.IN_PROGRESS_MULTI_DISC_MIN_EACH_MINOR
    ) {
      currentPathwayKey = 'majorWithMultipleDisciplines';
      detectedPathway = 'Major with Multiple Disciplines (In Progress)';
    } else if (majorB.credits >= rules.IN_PROGRESS_MINOR_MIN_B) {
      currentPathwayKey = 'majorWithMinor';
      detectedPathway = 'Major with Minor (In Progress)';
    } else {
      currentPathwayKey = 'singleMajor';
      detectedPathway = 'Single Major (In Progress)';
    }
  }

  // 1. 3-Year UG Degree Exit Check (After Semester 6)
  const exit3YrDeficits = [];
  if (sem1to6Credits < rules.EXIT_3YR_MIN_CREDITS) {
    exit3YrDeficits.push(`Total Sem 1–6 credits: ${sem1to6Credits}/${rules.EXIT_3YR_MIN_CREDITS} cr`);
  }
  if (foundationCredits.AEC < rules.FOUNDATION_BREAKDOWN.AEC) {
    exit3YrDeficits.push(`AEC: ${foundationCredits.AEC}/${rules.FOUNDATION_BREAKDOWN.AEC} cr`);
  }
  if (foundationCredits.MDC < rules.FOUNDATION_BREAKDOWN.MDC) {
    exit3YrDeficits.push(`MDC: ${foundationCredits.MDC}/${rules.FOUNDATION_BREAKDOWN.MDC} cr`);
  }
  if (rules.KKS_REQUIRED !== false && !hasKks) {
    exit3YrDeficits.push('Missing mandatory Kerala Knowledge System (MDC)');
  }
  if (foundationCredits.VAC < rules.FOUNDATION_BREAKDOWN.VAC) {
    exit3YrDeficits.push(`VAC: ${foundationCredits.VAC}/${rules.FOUNDATION_BREAKDOWN.VAC} cr`);
  }
  if (foundationCredits.SEC < rules.FOUNDATION_BREAKDOWN.SEC) {
    exit3YrDeficits.push(`SEC: ${foundationCredits.SEC}/${rules.FOUNDATION_BREAKDOWN.SEC} cr`);
  }
  const hasComponentFoundationDeficit =
    foundationCredits.AEC < rules.FOUNDATION_BREAKDOWN.AEC ||
    foundationCredits.MDC < rules.FOUNDATION_BREAKDOWN.MDC ||
    foundationCredits.VAC < rules.FOUNDATION_BREAKDOWN.VAC ||
    foundationCredits.SEC < rules.FOUNDATION_BREAKDOWN.SEC;
  if (!hasComponentFoundationDeficit && foundationTotal < rules.FOUNDATION_TOTAL_CREDITS) {
    exit3YrDeficits.push(`Foundation Total: ${foundationTotal}/${rules.FOUNDATION_TOTAL_CREDITS} cr`);
  }
  if (rules.INTERNSHIP_REQUIRED !== false && internshipCredits < rules.INTERNSHIP_CREDITS) {
    exit3YrDeficits.push(`Internship: ${internshipCredits}/${rules.INTERNSHIP_CREDITS} cr (mandatory by Sem 5)`);
  }
  if (totalDisciplineCredits < rules.DISCIPLINE_3YR_MIN_CREDITS) {
    exit3YrDeficits.push(`Discipline Pathway: ${totalDisciplineCredits}/${rules.DISCIPLINE_3YR_MIN_CREDITS} cr`);
  } else if (matchedPathways.length === 0) {
    exit3YrDeficits.push('No complete 3-Year Discipline Pathway satisfied yet');
  }

  const exit3YrExceedsMax = sem1to6Credits > rules.EXIT_3YR_MAX_CREDITS;
  const exit3YrEligible = exit3YrDeficits.length === 0 && !exit3YrExceedsMax;

  // 2. 4-Year UG Degree Exit Check (After Semester 8)
  const exit4YrDeficits = [];
  if (totalCredits < rules.EXIT_4YR_MIN_CREDITS) {
    exit4YrDeficits.push(`Total credits: ${totalCredits}/${rules.EXIT_4YR_MIN_CREDITS} cr`);
  }
  if (sem1to6Credits < rules.EXIT_3YR_MIN_CREDITS) {
    exit4YrDeficits.push(`Sem 1–6 prerequisite: ${sem1to6Credits}/${rules.EXIT_3YR_MIN_CREDITS} cr`);
  }
  if (sem7to8Credits < rules.EXIT_4YR_SEM78_CREDITS && totalCredits < rules.EXIT_4YR_MIN_CREDITS) {
    exit4YrDeficits.push(`Sem 7–8 credits: ${sem7to8Credits}/${rules.EXIT_4YR_SEM78_CREDITS} cr`);
  }
  const exit4YrExceedsMax = totalCredits > rules.EXIT_4YR_MAX_CREDITS;
  const exit4YrEligible = exit3YrEligible && totalCredits >= rules.EXIT_4YR_MIN_CREDITS && !exit4YrExceedsMax;
  if (!exit3YrEligible && exit4YrDeficits.length === 0) {
    exit4YrDeficits.push('3-Year Exit criteria not yet satisfied');
  }

  const transferInfo = analyzeStudentTransfers(student, customCollegeMap, customSubjectMap);
  const admissionYear =
    inferAdmissionYearFromPrn(student.prn) ||
    transferInfo.admissionYearFromSeat ||
    streamInfo.admissionYearFromTerm;
  const maxCompletionYear = admissionYear ? admissionYear + rules.MAX_YEARS_DURATION : null;
  const maxSemesterReached = semestersPresent.size > 0 ? Math.max(...Array.from(semestersPresent)) : 0;
  const fastTrackEligible = exit4YrEligible && maxSemesterReached > 0 && maxSemesterReached <= rules.FAST_TRACK_SEMESTERS;

  // 3. 4th-Year Entry A: 4-Year UG Honours (Clauses 10.3.1 & 14.4)
  const foundationComponentsMet =
    foundationTotal >= rules.FOUNDATION_TOTAL_CREDITS &&
    foundationCredits.AEC >= rules.FOUNDATION_BREAKDOWN.AEC &&
    foundationCredits.MDC >= rules.FOUNDATION_BREAKDOWN.MDC &&
    foundationCredits.VAC >= rules.FOUNDATION_BREAKDOWN.VAC &&
    foundationCredits.SEC >= rules.FOUNDATION_BREAKDOWN.SEC &&
    (rules.KKS_REQUIRED === false || hasKks);
  const disciplineAndInternMet =
    rules.INTERNSHIP_REQUIRED === false
      ? totalDisciplineCredits >= rules.DISCIPLINE_3YR_MIN_CREDITS
      : internshipCredits >= rules.INTERNSHIP_CREDITS &&
        totalDisciplineCredits + internshipCredits >= rules.MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP;
  const clause10_3_1Met =
    sem1to6Credits >= rules.EXIT_3YR_MIN_CREDITS &&
    foundationComponentsMet &&
    disciplineAndInternMet;

  const isDoubleMajor = pathways.doubleMajor.met;
  const doubleMajorClause14_4Note = isDoubleMajor
    ? `Clause 14.4: Double Major (${majorA.subjectLabel} + ${majorB.subjectLabel}) does not extend to 4th year. Choose ${majorA.subjectLabel} for Honours directly, or choose ${majorB.subjectLabel} and earn +${rules.DOUBLE_MAJOR_B_HONOURS_BRIDGE_CREDITS} bridge credits at Level 300–399 in ${majorB.subjectCode} during 4th year.`
    : '';

  // Assign official FYUGP Major / Minor roles to each DSC/DSE discipline
  const disciplineRoleByCode = {};
  if (disciplines.length > 0) {
    if (isDoubleMajor || detectedPathway.startsWith('Double Major')) {
      disciplines[0].role = 'Major A';
      disciplineRoleByCode[disciplines[0].subjectCode] = 'Major A';
      if (disciplines[1]) {
        disciplines[1].role = 'Major B';
        disciplineRoleByCode[disciplines[1].subjectCode] = 'Major B';
      }
      for (let idx = 2; idx < disciplines.length; idx++) {
        disciplines[idx].role = 'Other Discipline';
        disciplineRoleByCode[disciplines[idx].subjectCode] = 'Other Discipline';
      }
    } else if (
      pathways.majorWithMultipleDisciplines.met ||
      (disciplines.length >= 3 && disciplines[1].credits > 0 && disciplines[2].credits > 0)
    ) {
      disciplines[0].role = 'Major';
      disciplineRoleByCode[disciplines[0].subjectCode] = 'Major';
      disciplines[1].role = 'Minor 1';
      disciplineRoleByCode[disciplines[1].subjectCode] = 'Minor 1';
      disciplines[2].role = 'Minor 2';
      disciplineRoleByCode[disciplines[2].subjectCode] = 'Minor 2';
      for (let idx = 3; idx < disciplines.length; idx++) {
        disciplines[idx].role = 'Other Discipline';
        disciplineRoleByCode[disciplines[idx].subjectCode] = 'Other Discipline';
      }
    } else {
      disciplines[0].role = 'Major';
      disciplineRoleByCode[disciplines[0].subjectCode] = 'Major';
      if (disciplines[1]) {
        disciplines[1].role = 'Minor';
        disciplineRoleByCode[disciplines[1].subjectCode] = 'Minor';
      }
    }
  }

  const detectedMajor = disciplines[0] || emptyDisc;
  const detectedMinors = isDoubleMajor || detectedPathway.startsWith('Double Major')
    ? []
    : disciplines.slice(1).filter((d) => d.role === 'Minor' || d.role === 'Minor 1' || d.role === 'Minor 2');
  const primaryMinor = detectedMinors[0] || emptyDisc;
  const secondaryMinor = detectedMinors[1] || emptyDisc;

  // 4. 4th-Year Entry B: 4-Year UG Honours with Research (Clauses 3.9, 3.10, 3.11)
  const cumulativePercent = sem1to6Max > 0 ? Number(((sem1to6Obtained / sem1to6Max) * 100).toFixed(2)) : null;
  const estimatedCgpa = cumulativePercent !== null ? Number((cumulativePercent / 10).toFixed(2)) : null;
  const clause3_10Met =
    cumulativePercent !== null &&
    cumulativePercent >= rules.RESEARCH_MIN_PERCENT &&
    estimatedCgpa !== null &&
    estimatedCgpa >= rules.RESEARCH_MIN_CGPA;
  const honoursWithResearchAcademicEligible = clause10_3_1Met && clause3_10Met;

  // 5. Semester 6 / Exit Course Selection Planner (Exact Subject-Wise & Foundation Credits Needed)
  const foundCourseCr = rules.FOUNDATION_COURSE_CREDITS || 3;
  const discCourseCr = rules.DISCIPLINE_COURSE_CREDITS || 4;
  const kksRequired = rules.KKS_REQUIRED !== false;
  const internshipRequired = rules.INTERNSHIP_REQUIRED !== false;

  const foundationNeeds = [
    {
      key: 'AEC',
      label: 'AEC',
      current: foundationCredits.AEC,
      target: rules.FOUNDATION_BREAKDOWN.AEC,
      neededCredits: Math.max(0, rules.FOUNDATION_BREAKDOWN.AEC - foundationCredits.AEC),
      neededCourses: Math.ceil(Math.max(0, rules.FOUNDATION_BREAKDOWN.AEC - foundationCredits.AEC) / foundCourseCr),
      note: ''
    },
    {
      key: 'MDC',
      label: 'MDC',
      current: foundationCredits.MDC,
      target: rules.FOUNDATION_BREAKDOWN.MDC,
      neededCredits: Math.max(
        0,
        rules.FOUNDATION_BREAKDOWN.MDC - foundationCredits.MDC,
        kksRequired && !hasKks ? foundCourseCr : 0
      ),
      neededCourses: Math.ceil(
        Math.max(0, rules.FOUNDATION_BREAKDOWN.MDC - foundationCredits.MDC, kksRequired && !hasKks ? foundCourseCr : 0) / foundCourseCr
      ),
      note: kksRequired && !hasKks ? 'Include 1 mandatory KKS (MDC 3)' : ''
    },
    {
      key: 'VAC',
      label: 'VAC',
      current: foundationCredits.VAC,
      target: rules.FOUNDATION_BREAKDOWN.VAC,
      neededCredits: Math.max(0, rules.FOUNDATION_BREAKDOWN.VAC - foundationCredits.VAC),
      neededCourses: Math.ceil(Math.max(0, rules.FOUNDATION_BREAKDOWN.VAC - foundationCredits.VAC) / foundCourseCr),
      note: ''
    },
    {
      key: 'SEC',
      label: 'SEC',
      current: foundationCredits.SEC,
      target: rules.FOUNDATION_BREAKDOWN.SEC,
      neededCredits: Math.max(0, rules.FOUNDATION_BREAKDOWN.SEC - foundationCredits.SEC),
      neededCourses: Math.ceil(Math.max(0, rules.FOUNDATION_BREAKDOWN.SEC - foundationCredits.SEC) / foundCourseCr),
      note: ''
    }
  ];

  const componentDeficitSum = foundationNeeds.reduce((sum, f) => sum + f.neededCredits, 0);
  const foundationNeededTotal = Math.max(
    componentDeficitSum,
    Math.max(0, rules.FOUNDATION_TOTAL_CREDITS - foundationTotal)
  );
  const internshipNeededCredits = internshipRequired ? Math.max(0, rules.INTERNSHIP_CREDITS - internshipCredits) : 0;
  const baseNonDiscNeeded = foundationNeededTotal + internshipNeededCredits;

  const majorLabel = majorA.subjectCode !== '-' ? majorA.subjectLabel : 'Major Discipline';
  const minor1Label = majorB.subjectCode !== '-' ? majorB.subjectLabel : 'Minor Discipline';
  const minor2Label = thirdDisc.subjectCode !== '-' ? thirdDisc.subjectLabel : '2nd Minor Discipline';

  const makeSubjectNeed = (role, subjectCode, subjectLabel, currentCredits, targetCredits, extraNote = '') => {
    const neededCredits = Math.max(0, targetCredits - currentCredits);
    return {
      role,
      subjectCode,
      subjectLabel,
      currentCredits,
      targetCredits,
      neededCredits,
      neededCourses: Math.ceil(neededCredits / discCourseCr),
      extraNote
    };
  };

  const formatPlanSummary = (subjectNeeds = [], met = false) => {
    if (met && baseNonDiscNeeded === 0) return 'All criteria satisfied ✓';
    const parts = [];
    for (let i = 0; i < subjectNeeds.length; i++) {
      const sn = subjectNeeds[i];
      if (sn.neededCredits > 0) {
        const tag = sn.subjectCode && sn.subjectCode !== '-' ? sn.subjectCode : sn.role;
        parts.push(`${sn.neededCredits} cr in ${tag} (${sn.neededCourses}×${discCourseCr}cr)${sn.extraNote ? ` [${sn.extraNote}]` : ''}`);
      } else if (sn.extraNote) {
        parts.push(sn.extraNote);
      }
    }
    for (let i = 0; i < foundationNeeds.length; i++) {
      const fn = foundationNeeds[i];
      if (fn.neededCredits > 0) {
        parts.push(`${fn.neededCredits} cr ${fn.label}${fn.note ? ' (KKS)' : ''}`);
      }
    }
    if (internshipNeededCredits > 0) {
      parts.push(`${internshipNeededCredits} cr Internship`);
    }
    return parts.length > 0 ? `Need ${parts.join(' · ')}` : 'All criteria satisfied ✓';
  };

  const l300Deficit = Math.max(0, rules.MAJOR_LEVEL_300_PLUS_MIN_COURSES - majorA.level300PlusCount);
  const singleMajorNeeds = [
    makeSubjectNeed(
      'Major',
      majorA.subjectCode,
      majorLabel,
      majorA.credits,
      rules.MAJOR_MIN_CREDITS,
      l300Deficit > 0 ? `incl. ${l300Deficit} L300+` : ''
    ),
    makeSubjectNeed(
      'Other Disciplines',
      'OTHER',
      'Any Other Discipline(s)',
      otherDisciplinesCredits,
      rules.SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS
    )
  ];

  const majorWithMinorNeeds = [
    makeSubjectNeed('Major', majorA.subjectCode, majorLabel, majorA.credits, rules.MAJOR_MIN_CREDITS),
    makeSubjectNeed('Minor', majorB.subjectCode, minor1Label, majorB.credits, rules.MINOR_MIN_CREDITS)
  ];

  const majorMultiDiscNeeds = [
    makeSubjectNeed('Major', majorA.subjectCode, majorLabel, majorA.credits, rules.MAJOR_MIN_CREDITS),
    makeSubjectNeed('Minor 1', majorB.subjectCode, minor1Label, majorB.credits, rules.MULTI_DISC_EACH_MINOR_CREDITS),
    makeSubjectNeed('Minor 2', thirdDisc.subjectCode, minor2Label, thirdDisc.credits, rules.MULTI_DISC_EACH_MINOR_CREDITS)
  ];

  const doubleMajorNeeds = [
    makeSubjectNeed('Major A', majorA.subjectCode, majorLabel, majorA.credits, rules.MAJOR_MIN_CREDITS),
    makeSubjectNeed('Major B', majorB.subjectCode, minor1Label, majorB.credits, rules.DOUBLE_MAJOR_B_MIN_CREDITS)
  ];

  const multidiscNeeds = [
    makeSubjectNeed(
      'Combined Disciplines + Internship',
      'MULTI',
      `Constituent Disciplines (+ ${rules.INTERNSHIP_CREDITS} cr Internship)`,
      totalDisciplineCredits + internshipCredits,
      rules.MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP
    )
  ];

  const buildPathwayPlan = (key, label, met, subjectNeeds) => {
    const subjectNeedsSum = subjectNeeds.reduce((s, n) => s + n.neededCredits, 0);
    const disciplineNeededCredits =
      key === 'multidisciplinary'
        ? subjectNeedsSum
        : Math.max(subjectNeedsSum, Math.max(0, rules.DISCIPLINE_3YR_MIN_CREDITS - totalDisciplineCredits));
    const totalAdditionalCredits = Math.max(
      disciplineNeededCredits + baseNonDiscNeeded,
      Math.max(0, rules.EXIT_3YR_MIN_CREDITS - sem1to6Credits)
    );
    return {
      key,
      label,
      met,
      disciplineNeededCredits,
      totalAdditionalCredits,
      subjectNeeds,
      summaryText: formatPlanSummary(subjectNeeds, met),
      isClosest: false
    };
  };

  const pathwayPlans = [
    buildPathwayPlan('singleMajor', 'Single Major', pathways.singleMajor.met, singleMajorNeeds),
    buildPathwayPlan('majorWithMinor', 'Major with Minor / Vocational Minor', pathways.majorWithMinor.met, majorWithMinorNeeds),
    buildPathwayPlan('majorWithMultipleDisciplines', 'Major with Multiple Disciplines', pathways.majorWithMultipleDisciplines.met, majorMultiDiscNeeds),
    buildPathwayPlan('doubleMajor', 'Double Major', pathways.doubleMajor.met, doubleMajorNeeds),
    buildPathwayPlan('multidisciplinary', 'Multidisciplinary / Interdisciplinary', pathways.multidisciplinary.met, multidiscNeeds)
  ].sort((a, b) => {
    if (a.met !== b.met) return a.met ? -1 : 1;
    return a.totalAdditionalCredits - b.totalAdditionalCredits;
  });

  if (pathwayPlans.length > 0) {
    pathwayPlans[0].isClosest = true;
  }

  // All secondary disciplines (useful when a student has 2+ minors to compare how many credits each needs)
  const secondaryMinorOptions = disciplines.slice(1).map((d) => ({
    subjectCode: d.subjectCode,
    subjectLabel: d.subjectLabel,
    currentCredits: d.credits,
    neededForMinor24: Math.max(0, rules.MINOR_MIN_CREDITS - d.credits),
    neededCoursesForMinor24: Math.ceil(Math.max(0, rules.MINOR_MIN_CREDITS - d.credits) / discCourseCr),
    neededForMulti12: Math.max(0, rules.MULTI_DISC_EACH_MINOR_CREDITS - d.credits),
    neededCoursesForMulti12: Math.ceil(Math.max(0, rules.MULTI_DISC_EACH_MINOR_CREDITS - d.credits) / discCourseCr)
  }));

  const closestPathway = pathwayPlans[0] || null;
  const recommendedActionLine = exit3YrEligible
    ? `Ready for 3-Yr UG Exit (${closestPathway?.label || detectedPathway})`
    : closestPathway
      ? `${closestPathway.label}: ${closestPathway.summaryText}`
      : 'Upload DSC/Foundation courses to compute exit plan';

  const exitPlanner = {
    foundationNeeds,
    foundationNeededTotal,
    internshipNeededCredits,
    pathwayPlans,
    closestPathway,
    secondaryMinorOptions,
    recommendedActionLine
  };

  return {
    programmeTag: streamInfo.primaryTag,
    programmeTags: streamInfo.tags,
    transferInfo,
    totalCredits,
    sem1to6Credits,
    sem7to8Credits,
    foundationTotal,
    foundationCredits,
    foundationCounts,
    hasKks,
    kksCourses,
    internshipCredits,
    internshipCount,
    internshipCompletedBySem5,
    totalDisciplineCredits,
    totalDisciplineCourses,
    disciplines,
    majorA,
    majorB,
    thirdDisc,
    detectedMajor,
    detectedMinors,
    primaryMinor,
    secondaryMinor,
    disciplineRoleByCode,
    otherDisciplinesCredits,
    pathways,
    matchedPathways,
    currentPathwayKey,
    isPathwayCompleted,
    detectedPathway,
    isDoubleMajor,
    cumulativePercent,
    estimatedCgpa,
    sem1to6Obtained,
    sem1to6Max,
    admissionYear,
    maxCompletionYear,
    maxSemesterReached,
    appliedRules: rules,
    hasCustomStreamOverride: Boolean(
      cfg?.streamOverrides?.[streamInfo.primaryTag] &&
        Object.keys(cfg.streamOverrides[streamInfo.primaryTag]).length > 0
    ),
    exit3Yr: {
      eligible: exit3YrEligible,
      exceedsMax: exit3YrExceedsMax,
      creditsRemaining: Math.max(0, rules.EXIT_3YR_MIN_CREDITS - sem1to6Credits),
      deficits: exit3YrDeficits
    },
    exit4Yr: {
      eligible: exit4YrEligible,
      exceedsMax: exit4YrExceedsMax,
      creditsRemaining: Math.max(0, rules.EXIT_4YR_MIN_CREDITS - totalCredits),
      fastTrackEligible,
      deficits: exit4YrDeficits
    },
    honoursEntry: {
      eligible: clause10_3_1Met,
      clause10_3_1Met,
      doubleMajorRestriction: isDoubleMajor,
      clause14_4Note: doubleMajorClause14_4Note
    },
    honoursResearchEntry: {
      eligible: honoursWithResearchAcademicEligible,
      clause10_3_1Met,
      clause3_10Met,
      clause3_9Note: 'Clause 3.9: Offering department must be a recognized research department or have ≥ 2 PhD faculty (subject to seat capacity).',
      clause3_11Note: 'Clause 3.11: Student must be mentored by a faculty member holding a PhD.'
    },
    exitPlanner
  };
};
