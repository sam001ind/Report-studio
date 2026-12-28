/**
 * Multi-University FYUGP / NEP Academic Credit, Degree Exit & Progression Audit Engine
 *
 * Fully driven by the active University Profile in fyugpRulesConfig.js (Kannur University
 * FYUGP 2024 Regulations by default):
 * - Configurable course-code prefixes, foundation categories (with optional per-category credits
 *   & aliases), discipline categories, major/minor pool categories, level cutoff & internship rules.
 * - Generalized 0..N mandatory course rules (NOT fixed to KKS or MDC — can target any foundation
 *   category, discipline category, or ANY category, with per-stream exemption toggles).
 * - Configurable pathway labels/enablement, exit credit caps, 4th-year Honours / Research gates,
 *   and clause/policy text notes.
 */

import { KANNUR_SUBJECT_NAMES } from './adesSimulationHelpers.js';
import { getActiveSubjectCodeMap } from '../data/subjectIdentificationData.js';
import {
  DEFAULT_BASE_RULES,
  DEFAULT_KKS_CONFIG,
  DEFAULT_PATHWAY_CONFIG,
  getActiveFyugpRulesConfig,
  hasSemesterPaperExceptionCondition,
  parsePaperCountRule,
  resolveStreamRules,
  sanitizeFyugpRulesConfig,
  SEMESTER_PAPER_RULE_SEMESTERS,
  semesterPaperPermissionId
} from '../data/fyugpRulesConfig.js';

export const FYUGP_RULES = DEFAULT_BASE_RULES;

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

const compiledContextCache = new WeakMap();

const compileRulesContext = (rawConfig) => {
  const cfgRef = rawConfig || getActiveFyugpRulesConfig();
  if (compiledContextCache.has(cfgRef)) {
    return compiledContextCache.get(cfgRef);
  }

  const cfg = rawConfig ? sanitizeFyugpRulesConfig(rawConfig) : cfgRef;
  const cc = cfg.courseClassification;
  const foundationList = Array.isArray(cc?.foundationCategories) ? cc.foundationCategories : [];
  const disciplineList = Array.isArray(cc?.disciplineCategories) && cc.disciplineCategories.length > 0
    ? cc.disciplineCategories
    : ['DSC'];
  const majorPoolSet = new Set(
    Array.isArray(cc?.majorPoolCategories) && cc.majorPoolCategories.length > 0
      ? cc.majorPoolCategories
      : disciplineList
  );
  const projectCatSet = new Set(
    Array.isArray(cc?.projectCategories) ? cc.projectCategories : ['PRO', 'PRJ', 'RES', 'CAP', 'DIS']
  );
  const vocationalKeywords = Array.isArray(cc?.vocationalMinorKeywords)
    ? cc.vocationalMinorKeywords.map((k) => String(k || '').toUpperCase()).filter(Boolean)
    : ['VOC', 'BVOC', 'VOCATIONAL'];
  const vocationalSubjectSet = new Set(
    Array.isArray(cc?.vocationalSubjectCodes)
      ? cc.vocationalSubjectCodes.map((c) => String(c || '').toUpperCase()).filter(Boolean)
      : []
  );
  const level300Min = Number.isFinite(Number(cc?.level300Min)) ? Number(cc.level300Min) : 300;

  // Map every foundation category code & alias -> canonical foundation entry
  const foundationByCode = new Map();
  const catTokenToCanonical = new Map();
  for (let i = 0; i < foundationList.length; i++) {
    const fc = foundationList[i];
    foundationByCode.set(fc.code, fc);
    catTokenToCanonical.set(fc.code, fc.code);
    if (Array.isArray(fc.aliases)) {
      for (let j = 0; j < fc.aliases.length; j++) {
        const al = fc.aliases[j];
        if (al && !catTokenToCanonical.has(al)) {
          catTokenToCanonical.set(al, fc.code);
        }
      }
    }
  }
  for (let i = 0; i < disciplineList.length; i++) {
    const dc = disciplineList[i];
    if (dc && !catTokenToCanonical.has(dc)) {
      catTokenToCanonical.set(dc, dc);
    }
  }

  const allCatTokens = Array.from(catTokenToCanonical.keys()).sort((a, b) => b.length - a.length);
  const allCatPattern = allCatTokens.length > 0 ? allCatTokens.map(escapeRegexLiteral).join('|') : 'DSC';

  // University code prefix pattern
  const prefixParts = [];
  const configuredPrefixes = Array.isArray(cc?.universityPrefixes)
    ? [...cc.universityPrefixes].sort((a, b) => b.length - a.length)
    : [];
  for (let i = 0; i < configuredPrefixes.length; i++) {
    if (configuredPrefixes[i]) prefixParts.push(escapeRegexLiteral(configuredPrefixes[i]));
  }
  if (cc?.allowAnyTwoLetterPrefix !== false) {
    prefixParts.push('[A-Z]{2}');
  }
  const prefixPattern = prefixParts.length > 0 ? prefixParts.join('|') : '[A-Z]{2,4}';

  // Internship patterns
  const intCodeKws = Array.isArray(cc?.internship?.codeKeywords)
    ? [...cc.internship.codeKeywords].sort((a, b) => b.length - a.length)
    : ['INTERN', 'INT', 'OJT'];
  const longIntCodeKws = intCodeKws.filter((k) => k.length >= 4);
  const intTitleKws = Array.isArray(cc?.internship?.titleKeywords)
    ? cc.internship.titleKeywords
    : ['INTERNSHIP'];

  const intPrefixRe =
    intCodeKws.length > 0
      ? new RegExp(`^(?:${prefixPattern})0*[1-8S](?:${intCodeKws.map(escapeRegexLiteral).join('|')})`)
      : null;
  const intAnywhereRe =
    longIntCodeKws.length > 0
      ? new RegExp(`(?:${longIntCodeKws.map(escapeRegexLiteral).join('|')})`)
      : null;
  const intSemRe = new RegExp(`^(?:${prefixPattern})0*([1-8])`);
  const intTitleChecks = intTitleKws
    .filter(Boolean)
    .map((kw) => {
      const upper = String(kw).toUpperCase();
      if (/^[A-Z0-9]+$/.test(upper)) {
        return new RegExp(`\\b${escapeRegexLiteral(upper)}\\b`);
      }
      return upper;
    });

  const stdCodeRe = new RegExp(`^(?:${prefixPattern})0*([1-8S])(${allCatPattern})\\d?([A-Z]{2,4})(\\d{3})`);
  const catFallbackRe = new RegExp(`(${allCatPattern})`);
  const subjFallbackRe = new RegExp(`(?:${allCatPattern})\\d?([A-Z]{2,4})`);

  // Pre-compile mandatory rules
  const compiledMandatory = (Array.isArray(cfg.mandatoryCourses) ? cfg.mandatoryCourses : [])
    .filter((r) => r && r.enabled !== false)
    .map((r) => ({
      ...r,
      allowedCatSet: new Set(Array.isArray(r.allowedCategories) ? r.allowedCategories : []),
      subjectCodeSet: new Set(Array.isArray(r.subjectCodes) ? r.subjectCodes : []),
      explicitCodeSet: new Set(Array.isArray(r.explicitCourseCodes) ? r.explicitCourseCodes : []),
      titleKwsUpper: (Array.isArray(r.titleKeywords) ? r.titleKeywords : [])
        .map((kw) => String(kw || '').toUpperCase())
        .filter(Boolean)
    }));

  const ctx = {
    cfg,
    foundationList,
    foundationByCode,
    catTokenToCanonical,
    majorPoolSet,
    projectCatSet,
    vocationalKeywords,
    vocationalSubjectSet,
    level300Min,
    dueBySemester: Number.isFinite(Number(cc?.internship?.dueBySemester))
      ? Number(cc.internship.dueBySemester)
      : 5,
    intPrefixRe,
    intAnywhereRe,
    intSemRe,
    intTitleChecks,
    stdCodeRe,
    catFallbackRe,
    subjFallbackRe,
    compiledMandatory,
    defaultFallbackDisc: disciplineList[0] || 'DSC'
  };

  compiledContextCache.set(cfgRef, ctx);
  return ctx;
};

const evaluateMandatoryRulesForCourse = (
  ctx,
  { code, normalizedCode, nameUpper, category, subjectCode, semester, isInternship }
) => {
  const matchedIds = [];
  const matches = [];
  let isKks = false;
  let kksReason = '';

  for (let i = 0; i < ctx.compiledMandatory.length; i++) {
    const rule = ctx.compiledMandatory[i];
    const isExplicit = rule.explicitCodeSet.has(normalizedCode);
    const catAllowed = rule.allowedCatSet.size === 0 || rule.allowedCatSet.has(category);
    const hasTitleKw =
      rule.titleKwsUpper.length > 0 && rule.titleKwsUpper.some((kw) => nameUpper.includes(kw));
    const hasCodeToken =
      rule.subjectCodeSet.size > 0 &&
      rule.subjectCodeSet.has(subjectCode) &&
      (rule.targetSemester === 0 || semester === rule.targetSemester);
    const hasShortCodeMatch = rule.id === 'kks_mdc' && (subjectCode === 'KKS' || /KKS/.test(code));

    // Explicit approved codes match regardless of category; other matchers respect allowedCategories
    const matched = isExplicit || (!isInternship && catAllowed && (hasTitleKw || hasCodeToken || hasShortCodeMatch)) ||
      (isInternship && rule.allowedCatSet.size === 0 && hasTitleKw);

    if (!matched) continue;

    let reason;
    if (isExplicit) {
      reason = rule.id === 'kks_mdc' ? 'Approved KKS course code list' : `Approved ${rule.name} code list`;
    } else if (hasCodeToken) {
      reason =
        rule.id === 'kks_mdc'
          ? `Cl. 14.8.1/14.8.3 Sem ${rule.targetSemester} Language MDC 3 (KS)`
          : `${rule.clauseLabel ? `${rule.clauseLabel} ` : ''}${rule.targetSemester > 0 ? `Sem ${rule.targetSemester} ` : ''}${subjectCode} match`;
    } else if (hasTitleKw) {
      reason =
        rule.id === 'kks_mdc'
          ? 'Cl. 3.21 Kerala-specific MDC (KS)'
          : `${rule.clauseLabel ? `${rule.clauseLabel} ` : ''}Title keyword match`;
    } else {
      reason = 'KKS MDC';
    }

    matchedIds.push(rule.id);
    matches.push({ ruleId: rule.id, ruleName: rule.name, reason });
    if (rule.id === 'kks_mdc') {
      isKks = true;
      kksReason = reason;
    }
  }

  return { matchedIds, matches, isKks, kksReason };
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
 * Decodes a University Seat Number such as "SS24BOTR910":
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
 * Detects Programme Stream (FYUGP, FYIMP, SLL, custom streams, or Other)
 * and optional scheme/admission year directly from the Program Term Name string.
 */
export const detectProgrammeStream = (programTermName = '', rulesConfig = null) => {
  const text = String(programTermName || '').trim();
  if (!text) {
    return { tag: 'Other', tags: [], admissionYearFromTerm: null };
  }

  const ctx = compileRulesContext(rulesConfig);
  const cfg = ctx.cfg;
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

  const tag = tags.length > 0 ? tags[0] : 'Other';

  const yearTokens = Array.from(new Set([...activeStreams.map((s) => escapeRegexLiteral(s.id)), 'REGULAR', 'PRIVATE']));
  const yearRe = new RegExp(`(?:${yearTokens.join('|')})\\s*[-_ ]\\s*(20[1-3]\\d)\\b`, 'i');
  const yearMatch = text.match(yearRe) || text.match(/-(20[1-3]\d)-/);
  const admissionYearFromTerm = yearMatch ? parseInt(yearMatch[1], 10) : null;

  return { tag, tags, admissionYearFromTerm };
};

/**
 * Detects a student's primary programme stream tag across all their uploaded Programme Terms.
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

export const normalizeFyugpCourseCode = (code = '') =>
  String(code || '')
    .trim()
    .toUpperCase()
    .replace(/\s+/g, '')
    .replace(/[#:,;]+$/g, '');

/**
 * Classifies a course according to the active University Profile's courseClassification,
 * credit weights, and generalized 0..N mandatoryCourses rules.
 */
export const classifyFyugpCourse = (course = {}, customSubjectMap = null, rulesConfig = null, streamTag = '') => {
  const code = String(course.courseCode || '').trim().toUpperCase();
  const compactCode = normalizeFyugpCourseCode(code);
  const normalizedCode = compactCode.replace(/[^A-Z0-9]/g, '');
  const name = String(course.courseName || '').trim();
  const nameUpper = name.toUpperCase();
  const termName = String(course.programTermName || '');
  const termSem = parseSemesterNumberFromText(termName);

  const ctx = compileRulesContext(rulesConfig);
  const cfg = ctx.cfg;
  const effectiveStreamTag = streamTag || detectProgrammeStream(termName, cfg).tag;
  const rules = resolveStreamRules(cfg, effectiveStreamTag);
  const streamOverride = effectiveStreamTag && cfg?.streamOverrides ? cfg.streamOverrides[effectiveStreamTag] : null;
  const hasStreamFoundationCrOverride =
    streamOverride && streamOverride.FOUNDATION_COURSE_CREDITS !== undefined;

  // 1. Configurable Internship detection (code prefix keywords, long code keywords, title keywords)
  const isInternshipByTitle = ctx.intTitleChecks.some((check) =>
    check instanceof RegExp ? check.test(nameUpper) : nameUpper.includes(check)
  );
  const isInternship =
    (ctx.intPrefixRe && ctx.intPrefixRe.test(compactCode)) ||
    (ctx.intAnywhereRe && ctx.intAnywhereRe.test(compactCode)) ||
    isInternshipByTitle;

  if (isInternship) {
    const semDigit = compactCode.match(ctx.intSemRe);
    const codeSem = semDigit ? parseInt(semDigit[1], 10) : 0;
    const semester = termSem || codeSem || ctx.dueBySemester || 5;
    const lvlMatch = compactCode.match(/(\d{3})$/);
    const level = lvlMatch ? parseInt(lvlMatch[1], 10) : 301;
    const mand = evaluateMandatoryRulesForCourse(ctx, {
      code,
      normalizedCode,
      nameUpper,
      category: 'INT',
      subjectCode: 'INTERN',
      semester,
      isInternship: true
    });
    return {
      category: 'INT',
      rawCategory: 'INT',
      group: 'internship',
      subjectCode: 'INTERN',
      subjectName: 'Internship',
      subjectLabel: 'INTERN - Internship',
      semester,
      level,
      credits: rules.INTERNSHIP_CREDITS,
      isKks: mand.isKks,
      kksReason: mand.kksReason,
      matchedMandatoryRuleIds: mand.matchedIds,
      mandatoryMatches: mand.matches,
      isInternship: true,
      isFoundation: false,
      isDiscipline: false,
      isDscOrDse: false,
      isLevel300Plus: level >= ctx.level300Min,
      isLevel300To399: level >= ctx.level300Min && level < ctx.level300Min + 100
    };
  }

  // 2. Dynamic course code parsing driven by configured prefixes, foundation categories (+ aliases) & discipline categories
  const stdMatch = compactCode.match(ctx.stdCodeRe);
  let codeSem = 0;
  let rawCategory;
  let subjectCode;
  let level;

  if (stdMatch) {
    codeSem = stdMatch[1] === 'S' ? 0 : parseInt(stdMatch[1], 10);
    rawCategory = stdMatch[2];
    subjectCode = stdMatch[3];
    level = parseInt(stdMatch[4], 10);
  } else {
    const catFallback = compactCode.match(ctx.catFallbackRe);
    rawCategory = catFallback ? catFallback[1] : ctx.defaultFallbackDisc;
    const subjFallback = compactCode.match(ctx.subjFallbackRe);
    let rawSubj = subjFallback ? subjFallback[1] : 'GEN';
    // Strip trailing repeated placeholder letters from codes like KU007VACMBGXXXXXXX / KU5VACCSCWWWW
    if (/(?:X{2,}|W{2,})$/.test(compactCode) && rawSubj.length === 4 && (rawSubj.endsWith('X') || rawSubj.endsWith('W'))) {
      rawSubj = rawSubj.slice(0, 3);
    }
    subjectCode = rawSubj;
    const lvlFallback = compactCode.match(/(\d{3})(?:\([A-Z]\)|[A-Z])?$/);
    level = lvlFallback ? parseInt(lvlFallback[1], 10) : 100;
  }

  const category = ctx.catTokenToCanonical.get(rawCategory) || rawCategory;
  const semester = termSem || codeSem || 0;
  const foundationCatCfg = ctx.foundationByCode.get(category) || null;
  const isFoundation = Boolean(foundationCatCfg);
  const isDscOrDse = ctx.majorPoolSet.has(category);

  const mand = evaluateMandatoryRulesForCourse(ctx, {
    code,
    normalizedCode,
    nameUpper,
    category,
    subjectCode,
    semester,
    isInternship: false
  });

  // Per-category credit weight (if configured on foundation category and stream did not override default foundation credits)
  let credits;
  if (isFoundation) {
    if (!hasStreamFoundationCrOverride && foundationCatCfg.courseCredits && foundationCatCfg.courseCredits > 0) {
      credits = foundationCatCfg.courseCredits;
    } else {
      credits = rules.FOUNDATION_COURSE_CREDITS;
    }
  } else {
    credits = rules.DISCIPLINE_COURSE_CREDITS;
  }

  const subjectName = resolveKannurSubjectName(subjectCode, customSubjectMap);
  const subjectLabel = formatKannurSubjectLabel(subjectCode, customSubjectMap);

  const isProject = ctx.projectCatSet.has(category);
  const isVocational =
    ctx.vocationalSubjectSet.has(subjectCode) ||
    ctx.vocationalKeywords.some((kw) => compactCode.includes(kw) || nameUpper.includes(kw));

  return {
    category,
    rawCategory,
    group: isFoundation ? 'foundation' : 'discipline',
    subjectCode,
    subjectName,
    subjectLabel,
    semester,
    level,
    credits,
    isKks: mand.isKks,
    kksReason: mand.kksReason,
    matchedMandatoryRuleIds: mand.matchedIds,
    mandatoryMatches: mand.matches,
    isInternship: false,
    isFoundation,
    isDiscipline: !isFoundation,
    isDscOrDse,
    isProject,
    isVocational,
    isLevel300Plus: level >= ctx.level300Min,
    isLevel300To399: level >= ctx.level300Min && level < ctx.level300Min + 100
  };
};

const parseNumericVal = (v) => {
  if (v === null || v === undefined || v === '') return NaN;
  const n = Number(String(v).trim());
  return Number.isFinite(n) && n >= 0 ? n : NaN;
};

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

const parseSubjectGroupMembers = (rawMembers = []) => {
  const out = [];
  const list = Array.isArray(rawMembers) ? rawMembers : [];
  for (let i = 0; i < list.length; i++) {
    const raw = String(list[i] || '').trim().toUpperCase();
    if (!raw) continue;
    const aliases = Array.from(
      new Set(
        raw
          .split('/')
          .map((p) => p.replace(/[^A-Z0-9]/g, ''))
          .filter(Boolean)
      )
    );
    if (aliases.length > 0) {
      out.push(aliases);
    }
  }
  return out;
};

const resolveCanonicalSubjectName = (code = '', customSubjectMap = null) => {
  const clean = String(code || '').trim().toUpperCase();
  if (!clean) return '';
  const resolved = String(resolveKannurSubjectName(clean, customSubjectMap) || '').trim().toUpperCase();
  return resolved && resolved !== clean ? resolved : '';
};

const buildAutoKeywordsForCodes = (codes = [], customSubjectMap = null) => {
  const seen = new Set();
  const out = [];
  for (let i = 0; i < codes.length; i++) {
    const resolved = resolveCanonicalSubjectName(codes[i], customSubjectMap);
    if (!resolved || seen.has(resolved)) continue;
    seen.add(resolved);
    out.push(resolved);
  }
  return out;
};

const buildExcludeKeywordsForSide = (selfKeywords = [], otherKeywords = []) => {
  const excludes = new Set();
  for (let i = 0; i < selfKeywords.length; i++) {
    const selfKw = String(selfKeywords[i] || '').trim().toUpperCase();
    if (!selfKw) continue;
    for (let j = 0; j < otherKeywords.length; j++) {
      const otherKw = String(otherKeywords[j] || '').trim().toUpperCase();
      if (!otherKw || otherKw === selfKw) continue;
      if (otherKw.length > selfKw.length && otherKw.includes(selfKw)) {
        excludes.add(otherKw);
      }
    }
  }
  return Array.from(excludes);
};

const matchesRestrictionProgramme = ({
  progCodesSet,
  nameKeywords = [],
  excludeKeywords = [],
  seatProgCode = '',
  resolvedSeatName = '',
  termName = '',
  fallbackMajorCode = ''
}) => {
  const cleanSeatProg = String(seatProgCode || '').trim().toUpperCase();
  if (cleanSeatProg) {
    if (progCodesSet.has(cleanSeatProg)) return true;
    // Canonical subject-name alias match (e.g. rule has FNG, seat has FEN -> both "FUNCTIONAL ENGLISH")
    if (resolvedSeatName) {
      const excluded = excludeKeywords.some((ek) => ek && resolvedSeatName.includes(ek));
      if (!excluded && nameKeywords.some((kw) => kw && kw === resolvedSeatName)) {
        return true;
      }
      // Seat code IS a known different subject (e.g. BOT = Botany) -> do NOT fall back to termName (preserves transfer safety)
      return false;
    }
    // Seat code is unrecognized (e.g. generic BAE/BFE) -> safely fall through to termName keyword / fallbackMajor checks
  }
  const upperTerm = String(termName || '').trim().toUpperCase();
  if (upperTerm) {
    for (let i = 0; i < excludeKeywords.length; i++) {
      if (excludeKeywords[i] && upperTerm.includes(excludeKeywords[i])) {
        return false;
      }
    }
    for (let i = 0; i < nameKeywords.length; i++) {
      if (nameKeywords[i] && upperTerm.includes(nameKeywords[i])) {
        return true;
      }
    }
    if (nameKeywords.length > 0) return false;
  }
  const cleanMajor = String(fallbackMajorCode || '').trim().toUpperCase();
  if (cleanMajor) {
    return progCodesSet.has(cleanMajor);
  }
  return false;
};

const lookupPrnPermissionForRule = (prn = '', ruleId = '', prnPermissionsMap = null) => {
  const cleanPrn = String(prn || '').trim().toUpperCase().replace(/\s+/g, '');
  if (!cleanPrn || !prnPermissionsMap) return null;
  let records = null;
  if (prnPermissionsMap instanceof Map) {
    records = prnPermissionsMap.get(cleanPrn) || null;
  } else if (Array.isArray(prnPermissionsMap)) {
    records = prnPermissionsMap.filter(
      (item) => String(item?.prn || '').trim().toUpperCase().replace(/\s+/g, '') === cleanPrn
    );
  }
  if (!Array.isArray(records) || records.length === 0) return null;
  return records.find((r) => r.ruleId === ruleId) || records.find((r) => r.ruleId === '*') || null;
};

export const formatSemesterPaperViolation = (v) =>
  `S${v.semester} ${v.category} ${v.taken}/${v.required} (${v.shortBy > 0 ? `${v.shortBy} short` : `${v.excessBy} extra`})`;

export const evaluateStudentCourseRestrictions = (
  student = {},
  classifiedCourses = [],
  transferInfo = null,
  rulesConfig = null,
  prnPermissionsMap = null,
  detectedMajorCode = '',
  customSubjectMap = null,
  streamTag = ''
) => {
  const cfg = rulesConfig ? rulesConfig : getActiveFyugpRulesConfig();
  const rulesList = Array.isArray(cfg?.courseRestrictionRules)
    ? cfg.courseRestrictionRules.filter((r) => r && r.enabled !== false)
    : [];
  const emptyResult = {
    hasAnyFlag: false,
    hasUnpermittedViolation: false,
    hasPermittedExemption: false,
    blocksExitViolation: false,
    blockingFlags: [],
    unpermittedCount: 0,
    permittedCount: 0,
    totalFlaggedCourses: 0,
    flaggedCourseCodes: [],
    flaggedCourseCodeSet: new Set(),
    status: 'CLEAR',
    summaryText: '',
    flags: []
  };
  if (rulesList.length === 0 || !Array.isArray(classifiedCourses) || classifiedCourses.length === 0) {
    return emptyResult;
  }

  const allTermNamesText = Array.isArray(student.programTerms) ? student.programTerms.join(' | ') : '';
  const defaultSeatProgCode = String(transferInfo?.currentSeatProgrammeCode || '').trim().toUpperCase();
  const fallbackMajor = transferInfo?.hasProgrammeChange ? '' : detectedMajorCode;
  const flags = [];
  const allFlaggedCodes = [];
  const flaggedCourseCodeSet = new Set();

  const recordMatch = (matchedByCode, conflictPairsSet, rawCourse, info, seatRaw, subjCode, studentProgLabel) => {
    const code =
      normalizeFyugpCourseCode(rawCourse?.courseCode || '') ||
      String(rawCourse?.courseCode || rawCourse?.courseName || '').trim().toUpperCase();
    if (!code || matchedByCode.has(code)) return;
    const conflictPair = studentProgLabel ? `${studentProgLabel} → ${subjCode}` : subjCode;
    if (conflictPair) conflictPairsSet.add(conflictPair);
    matchedByCode.set(code, {
      courseCode: String(rawCourse?.courseCode || code).trim(),
      normalizedCode: code,
      courseName: String(rawCourse?.courseName || '').trim(),
      subjectCode: subjCode,
      category: String(info?.category || '').trim(),
      semester: Number(info?.semester || 0),
      seatNumber: String(seatRaw || '').trim(),
      programTermName: String(rawCourse?.programTermName || '').trim(),
      conflictPair
    });
  };

  const cleanStreamTag = String(streamTag || '').trim().toUpperCase();
  for (let rIdx = 0; rIdx < rulesList.length; rIdx++) {
    const rule = rulesList[rIdx];
    if (Array.isArray(rule.applyToStreams) && rule.applyToStreams.length > 0) {
      const allowedStreams = new Set(rule.applyToStreams.map((s) => String(s || '').trim().toUpperCase()).filter(Boolean));
      if (!cleanStreamTag || !allowedStreams.has(cleanStreamTag)) continue;
    }
    const allowedSemSet = Array.isArray(rule.applyToSemesters) && rule.applyToSemesters.length > 0
      ? new Set(rule.applyToSemesters.map((n) => Math.round(Number(n))).filter((n) => Number.isFinite(n) && n > 0))
      : null;
    const mode = rule.mode === 'mutual_group' ? 'mutual_group' : 'pair';
    const categoryFilter = Array.isArray(rule.restrictedCourseCategories) && rule.restrictedCourseCategories.length > 0
      ? new Set(rule.restrictedCourseCategories.map((c) => String(c || '').trim().toUpperCase()).filter(Boolean))
      : null;
    const excludeCategorySet = Array.isArray(rule.excludeCourseCategories) && rule.excludeCourseCategories.length > 0
      ? new Set(rule.excludeCourseCategories.map((c) => String(c || '').trim().toUpperCase()).filter(Boolean))
      : null;

    const categoryAllowed = (cat = '') => {
      const upperCat = String(cat || '').trim().toUpperCase();
      if (excludeCategorySet && upperCat && excludeCategorySet.has(upperCat)) return false;
      if (categoryFilter && !categoryFilter.has(upperCat)) return false;
      return true;
    };

    const matchedByCode = new Map();
    const conflictPairsSet = new Set();
    let matchedDirection = mode === 'mutual_group' ? 'mutual_group' : 'forward';
    let matchedRestrictedList;

    if (mode === 'mutual_group') {
      const rawMembers =
        Array.isArray(rule.groupMembers) && rule.groupMembers.length > 0
          ? rule.groupMembers
          : [
              ...(Array.isArray(rule.programmeSubjectCodes) ? rule.programmeSubjectCodes : []),
              ...(Array.isArray(rule.restrictedCourseSubjectCodes) ? rule.restrictedCourseSubjectCodes : [])
            ];
      const memberGroups = parseSubjectGroupMembers(rawMembers);
      if (memberGroups.length < 2) continue;

      const allCodesFlat = memberGroups.flat();
      matchedRestrictedList = allCodesFlat;

      const memberMeta = memberGroups.map((aliases) => {
        const autoKws = buildAutoKeywordsForCodes(aliases, customSubjectMap);
        return {
          aliases,
          label: aliases.join('/'),
          codeSet: new Set(aliases),
          nameKeywords: autoKws,
          excludeKeywords: []
        };
      });
      for (let m = 0; m < memberMeta.length; m++) {
        const othersKws = [];
        for (let j = 0; j < memberMeta.length; j++) {
          if (j !== m) othersKws.push(...memberMeta[j].nameKeywords);
        }
        memberMeta[m].excludeKeywords = buildExcludeKeywordsForSide(memberMeta[m].nameKeywords, othersKws);
      }

      const findMemberByCodeOrName = (code, resolvedName) => {
        const directIdx = memberMeta.findIndex((mm) => mm.codeSet.has(code));
        if (directIdx !== -1) return directIdx;
        if (resolvedName) {
          return memberMeta.findIndex(
            (mm) =>
              mm.nameKeywords.includes(resolvedName) &&
              !mm.excludeKeywords.some((ek) => ek && resolvedName.includes(ek))
          );
        }
        return -1;
      };

      for (let cIdx = 0; cIdx < classifiedCourses.length; cIdx++) {
        const entry = classifiedCourses[cIdx];
        const info = entry?.info || entry;
        const rawCourse = entry?.course || entry;
        const subjCode = String(info?.subjectCode || '').trim().toUpperCase();
        if (!subjCode || !categoryAllowed(info?.category)) continue;
        if (allowedSemSet && !allowedSemSet.has(Number(info?.semester || 0))) continue;

        const resolvedCourseName = resolveCanonicalSubjectName(subjCode, customSubjectMap);
        const courseGroupIdx = findMemberByCodeOrName(subjCode, resolvedCourseName);
        if (courseGroupIdx === -1) continue;

        const seatRaw = rawCourse?.seatNumber || '';
        const parsedCourseSeat = seatRaw ? parseSeatNumber(seatRaw, null, null) : null;
        const courseSeatProgCode = parsedCourseSeat?.parsed
          ? String(parsedCourseSeat.programmeCode || '').trim().toUpperCase()
          : defaultSeatProgCode;
        const resolvedSeatName = resolveCanonicalSubjectName(courseSeatProgCode, customSubjectMap);
        const courseTermName = String(rawCourse?.programTermName || allTermNamesText || '');

        let studentGroupIdx = -1;
        let matchedStudentCode = '';
        if (courseSeatProgCode) {
          studentGroupIdx = findMemberByCodeOrName(courseSeatProgCode, resolvedSeatName);
          matchedStudentCode = courseSeatProgCode;
        }
        // Only fall back to programTermName / fallbackMajor if seat code is absent OR unrecognized in Subject Master
        if (studentGroupIdx === -1 && (!courseSeatProgCode || !resolvedSeatName)) {
          // Pick best (longest matching) non-excluded keyword across group members
          let bestLen = -1;
          const upperTerm = courseTermName.toUpperCase();
          if (upperTerm) {
            for (let m = 0; m < memberMeta.length; m++) {
              const mm = memberMeta[m];
              if (mm.excludeKeywords.some((ek) => ek && upperTerm.includes(ek))) continue;
              for (let k = 0; k < mm.nameKeywords.length; k++) {
                const kw = mm.nameKeywords[k];
                if (kw && upperTerm.includes(kw) && kw.length > bestLen) {
                  bestLen = kw.length;
                  studentGroupIdx = m;
                  matchedStudentCode = mm.label;
                }
              }
            }
          }
          if (studentGroupIdx === -1 && fallbackMajor) {
            const cleanMaj = String(fallbackMajor).trim().toUpperCase();
            studentGroupIdx = findMemberByCodeOrName(cleanMaj, resolveCanonicalSubjectName(cleanMaj, customSubjectMap));
            matchedStudentCode = cleanMaj;
          }
        }

        // Prevent false self-conflict when two separate group entries resolve to the same canonical subject (e.g. FNG & FEN)
        const isSameCanonicalSubject =
          resolvedSeatName && resolvedCourseName && resolvedSeatName === resolvedCourseName;
        if (studentGroupIdx !== -1 && studentGroupIdx !== courseGroupIdx && !isSameCanonicalSubject) {
          recordMatch(
            matchedByCode,
            conflictPairsSet,
            rawCourse,
            info,
            seatRaw,
            subjCode,
            matchedStudentCode || memberMeta[studentGroupIdx].label
          );
        }
      }
    } else {
      const progCodes = Array.isArray(rule.programmeSubjectCodes)
        ? rule.programmeSubjectCodes.map((c) => String(c || '').trim().toUpperCase()).filter(Boolean)
        : [];
      const restrictedCodes = Array.isArray(rule.restrictedCourseSubjectCodes)
        ? rule.restrictedCourseSubjectCodes.map((c) => String(c || '').trim().toUpperCase()).filter(Boolean)
        : [];
      if (restrictedCodes.length === 0 && !rule.bidirectional) continue;

      const progCodesSet = new Set(progCodes);
      const restrictedCodesSet = new Set(restrictedCodes);
      const sideAAutoKws = buildAutoKeywordsForCodes(progCodes, customSubjectMap);
      const sideBAutoKws = buildAutoKeywordsForCodes(restrictedCodes, customSubjectMap);

      const explicitAKws = Array.isArray(rule.programmeNameKeywords)
        ? rule.programmeNameKeywords.map((k) => String(k || '').trim().toUpperCase()).filter(Boolean)
        : [];
      const explicitBKws = Array.isArray(rule.restrictedProgrammeNameKeywords)
        ? rule.restrictedProgrammeNameKeywords.map((k) => String(k || '').trim().toUpperCase()).filter(Boolean)
        : [];

      const sideAKws = explicitAKws.length > 0 ? explicitAKws : sideAAutoKws;
      const sideBKws = explicitBKws.length > 0 ? explicitBKws : sideBAutoKws;

      const sideAExcludes = Array.from(
        new Set([
          ...(Array.isArray(rule.excludeProgrammeKeywords)
            ? rule.excludeProgrammeKeywords.map((k) => String(k || '').trim().toUpperCase()).filter(Boolean)
            : []),
          ...buildExcludeKeywordsForSide([...sideAKws, ...sideAAutoKws], [...sideBKws, ...sideBAutoKws])
        ])
      );
      const sideBExcludes = Array.from(
        new Set([
          ...(Array.isArray(rule.restrictedExcludeProgrammeKeywords)
            ? rule.restrictedExcludeProgrammeKeywords.map((k) => String(k || '').trim().toUpperCase()).filter(Boolean)
            : []),
          ...buildExcludeKeywordsForSide([...sideBKws, ...sideBAutoKws], [...sideAKws, ...sideAAutoKws])
        ])
      );

      const directions = [
        {
          direction: 'forward',
          srcProgSet: progCodesSet,
          srcLabel: progCodes.join('/'),
          srcNameKws: sideAKws,
          srcExcludeKws: sideAExcludes,
          targetCourseSet: restrictedCodesSet,
          targetNameKws: sideBKws,
          targetExcludeKws: sideBExcludes,
          targetCodesList: restrictedCodes
        }
      ];
      if (rule.bidirectional && progCodes.length > 0 && restrictedCodes.length > 0) {
        directions.push({
          direction: 'reverse',
          srcProgSet: restrictedCodesSet,
          srcLabel: restrictedCodes.join('/'),
          srcNameKws: sideBKws,
          srcExcludeKws: sideBExcludes,
          targetCourseSet: progCodesSet,
          targetNameKws: sideAKws,
          targetExcludeKws: sideAExcludes,
          targetCodesList: progCodes
        });
      }

      matchedRestrictedList = rule.bidirectional
        ? Array.from(new Set([...progCodes, ...restrictedCodes]))
        : restrictedCodes;

      let sawForward = false;
      let sawReverse = false;

      for (let dIdx = 0; dIdx < directions.length; dIdx++) {
        const dir = directions[dIdx];
        if (dir.targetCourseSet.size === 0) continue;
        for (let cIdx = 0; cIdx < classifiedCourses.length; cIdx++) {
          const entry = classifiedCourses[cIdx];
          const info = entry?.info || entry;
          const rawCourse = entry?.course || entry;
          const subjCode = String(info?.subjectCode || '').trim().toUpperCase();
          if (!subjCode) continue;
          const resolvedCourseName = resolveCanonicalSubjectName(subjCode, customSubjectMap);
          const directCourseHit = dir.targetCourseSet.has(subjCode);
          const aliasCourseHit =
            !directCourseHit &&
            Boolean(resolvedCourseName) &&
            dir.targetNameKws.includes(resolvedCourseName) &&
            !dir.targetExcludeKws.some((ek) => ek && resolvedCourseName.includes(ek));
          if (!directCourseHit && !aliasCourseHit) continue;
          if (!categoryAllowed(info?.category)) continue;
          if (allowedSemSet && !allowedSemSet.has(Number(info?.semester || 0))) continue;

          const seatRaw = rawCourse?.seatNumber || '';
          const parsedCourseSeat = seatRaw ? parseSeatNumber(seatRaw, null, null) : null;
          const courseSeatProgCode = parsedCourseSeat?.parsed
            ? String(parsedCourseSeat.programmeCode || '').trim().toUpperCase()
            : defaultSeatProgCode;
          const resolvedSeatName = resolveCanonicalSubjectName(courseSeatProgCode, customSubjectMap);
          const courseTermName = String(rawCourse?.programTermName || allTermNamesText || '');

          // Prevent false self-conflict when seat & course share the same canonical subject name (e.g. FNG vs FEN)
          if (resolvedSeatName && resolvedCourseName && resolvedSeatName === resolvedCourseName) continue;

          const inProgramme = matchesRestrictionProgramme({
            progCodesSet: dir.srcProgSet,
            nameKeywords: dir.srcNameKws,
            excludeKeywords: dir.srcExcludeKws,
            seatProgCode: courseSeatProgCode,
            resolvedSeatName,
            termName: courseTermName,
            fallbackMajorCode: fallbackMajor
          });
          if (!inProgramme) continue;

          const srcProgLabel =
            courseSeatProgCode && (dir.srcProgSet.has(courseSeatProgCode) || Boolean(resolvedSeatName))
              ? courseSeatProgCode
              : dir.srcLabel;
          const beforeSize = matchedByCode.size;
          recordMatch(matchedByCode, conflictPairsSet, rawCourse, info, seatRaw, subjCode, srcProgLabel);
          if (matchedByCode.size > beforeSize) {
            if (dir.direction === 'forward') sawForward = true;
            else sawReverse = true;
          }
        }
      }
      matchedDirection = sawForward && sawReverse ? 'both' : sawReverse ? 'reverse' : 'forward';
      if (!rule.bidirectional) matchedRestrictedList = restrictedCodes;
    }

    if (matchedByCode.size === 0) continue;
    const flaggedCourses = Array.from(matchedByCode.values());
    const conflictPairs = Array.from(conflictPairsSet);
    const perm = lookupPrnPermissionForRule(student.prn, rule.id, prnPermissionsMap);
    for (let k = 0; k < flaggedCourses.length; k++) {
      const nc = flaggedCourses[k].normalizedCode;
      if (nc && !flaggedCourseCodeSet.has(nc)) {
        flaggedCourseCodeSet.add(nc);
        allFlaggedCodes.push(flaggedCourses[k].courseCode || nc);
      }
    }
    flags.push({
      ruleId: rule.id,
      ruleName: rule.name,
      mode,
      clauseLabel: rule.clauseLabel || '',
      note: rule.note || '',
      direction: matchedDirection,
      conflictPairs,
      restrictedSubjectCodes: matchedRestrictedList,
      flaggedCourses,
      blocksExit: Boolean(rule.blocksExit),
      hasUniversityPermission: Boolean(perm),
      permission: perm || null
    });
  }

  if (flags.length === 0) return emptyResult;
  const unpermittedFlags = flags.filter((f) => !f.hasUniversityPermission);
  const permittedFlags = flags.filter((f) => f.hasUniversityPermission);
  const blockingFlags = unpermittedFlags.filter((f) => f.blocksExit);
  const hasUnpermittedViolation = unpermittedFlags.length > 0;
  const hasPermittedExemption = permittedFlags.length > 0;
  const blocksExitViolation = blockingFlags.length > 0;
  const status = hasUnpermittedViolation
    ? 'FLAGGED_VIOLATION'
    : hasPermittedExemption
      ? 'UNIVERSITY_PERMITTED'
      : 'CLEAR';
  const summaryText = hasUnpermittedViolation
    ? `Flagged: ${allFlaggedCodes.join(', ')} (${unpermittedFlags.map((f) => f.ruleName).join('; ')})`
    : `University Permitted (PRN Flagged): ${allFlaggedCodes.join(', ')}`;

  return {
    hasAnyFlag: true,
    hasUnpermittedViolation,
    hasPermittedExemption,
    blocksExitViolation,
    blockingFlags,
    unpermittedCount: unpermittedFlags.length,
    permittedCount: permittedFlags.length,
    totalFlaggedCourses: allFlaggedCodes.length,
    flaggedCourseCodes: allFlaggedCodes,
    flaggedCourseCodeSet,
    status,
    summaryText,
    flags
  };
};

const comparePaperCount = (semester, category, text, taken) => {
  const rule = parsePaperCountRule(text);
  if (!rule) return null;
  const shortBy = Math.max(0, rule.min - taken);
  const excessBy = Math.max(0, taken - rule.max);
  return { semester, category, required: rule.text, taken, shortBy, excessBy, met: !shortBy && !excessBy, allowedBy: '' };
};

/** Unlike lookupPrnPermissionForRule, ignores "*" grants: those were given for restricted papers only. */
const lookupExactPrnPermission = (prn, ruleId, prnPermissionsMap) => {
  const perm = lookupPrnPermissionForRule(prn, ruleId, prnPermissionsMap);
  return perm?.ruleId === ruleId ? perm : null;
};

/**
 * Checks how many papers of each category the student has in every semester against the
 * semester-wise paper counts. Only semesters in which the student has papers are checked,
 * so later semesters that are not enrolled / uploaded yet are never reported as short.
 *
 * Two kinds of exception are respected, and reported separately from violations:
 * - rule-based: semesterPaperRules.exceptions whose conditions all match studentFacts
 * - individual: a PRN permission saved for semester paper counts (all semesters or one semester)
 */
export const evaluateSemesterPaperRules = (
  classifiedCourses = [],
  rulesConfig = null,
  streamTag = '',
  studentFacts = {},
  prnPermissionsMap = null
) => {
  const cfg = rulesConfig || getActiveFyugpRulesConfig();
  const paperRules = cfg?.semesterPaperRules;
  const result = {
    configured: false,
    blocksExit: Boolean(paperRules?.blocksExit),
    semesters: [],
    violations: [],
    hasViolation: false,
    exceptions: [],
    hasException: false,
    exceptionText: '',
    waivedPapers: {},
    waivedDegreePapers: {},
    unknownSemesterCount: 0,
    summaryText: ''
  };
  if (!paperRules || paperRules.enabled === false) return result;
  const base = paperRules.base || {};
  const cleanStreamTag = String(streamTag || '').trim().toUpperCase();
  const override = paperRules.streams?.[cleanStreamTag] || {};
  if (Object.keys(base).length === 0 && Object.keys(override).length === 0) return result;
  result.configured = true;

  const matchedExceptions = (paperRules.exceptions || []).filter((ex) => {
    if (ex.enabled === false || !hasSemesterPaperExceptionCondition(ex)) return false;
    if (ex.situation === 'prn_list') {
      if (!lookupExactPrnPermission(studentFacts.prn, ex.id, prnPermissionsMap)) return false;
    } else if (ex.situation !== 'any' && !(studentFacts.situations || []).includes(ex.situation)) {
      return false;
    }
    if (ex.applyToStreams.length > 0 && !ex.applyToStreams.includes(cleanStreamTag)) return false;
    if (ex.programmeSubjectCodes.length > 0 && !ex.programmeSubjectCodes.includes(studentFacts.programmeCode)) return false;
    return ex.admissionYears.length === 0 || ex.admissionYears.includes(String(studentFacts.admissionYear || ''));
  });

  // Papers these students need not take (lowest standard count minus lowest excepted count), over every
  // semester the exception covers, whether or not the student has reached that semester yet
  for (const semester of SEMESTER_PAPER_RULE_SEMESTERS) {
    const standardRow = { ...(base[semester] || {}), ...(override[semester] || {}) };
    for (const [category, text] of Object.entries(standardRow)) {
      const ex = matchedExceptions.findLast(
        (e) =>
          e.effect === 'counts' &&
          e.counts[category] !== undefined &&
          (e.applyToSemesters.length === 0 || e.applyToSemesters.includes(semester))
      );
      if (!ex?.waiveCredits) continue;
      const papers = (parsePaperCountRule(text)?.min || 0) - (parsePaperCountRule(ex.counts[category])?.min || 0);
      if (papers <= 0) continue;
      result.waivedPapers[category] = (result.waivedPapers[category] || 0) + papers;
      if (ex.waiveDegreeTotal) result.waivedDegreePapers[category] = (result.waivedDegreePapers[category] || 0) + papers;
    }
  }

  const countsBySem = new Map();
  for (let i = 0; i < classifiedCourses.length; i++) {
    const info = classifiedCourses[i]?.info;
    if (!info) continue;
    if (!(info.semester > 0)) {
      result.unknownSemesterCount += 1;
      continue;
    }
    let counts = countsBySem.get(info.semester);
    if (!counts) {
      counts = {};
      countsBySem.set(info.semester, counts);
    }
    counts[info.category] = (counts[info.category] || 0) + 1;
  }

  const semesters = Array.from(countsBySem.keys()).sort((a, b) => a - b);
  for (let s = 0; s < semesters.length; s++) {
    const semester = semesters[s];
    const standardRow = { ...(base[semester] || {}), ...(override[semester] || {}) };
    const semExceptions = matchedExceptions.filter(
      (ex) => ex.applyToSemesters.length === 0 || ex.applyToSemesters.includes(semester)
    );
    const exempting = semExceptions.find((ex) => ex.effect === 'exempt') || null;
    const exceptionByCategory = {};
    const row = { ...standardRow };
    for (let e = 0; e < semExceptions.length; e++) {
      if (semExceptions[e].effect !== 'counts') continue;
      for (const [category, text] of Object.entries(semExceptions[e].counts)) {
        row[category] = text;
        exceptionByCategory[category] = semExceptions[e];
      }
    }
    const permission =
      lookupExactPrnPermission(studentFacts.prn, semesterPaperPermissionId(semester), prnPermissionsMap) ||
      lookupExactPrnPermission(studentFacts.prn, semesterPaperPermissionId(), prnPermissionsMap);

    const counts = countsBySem.get(semester);
    const checks = [];
    for (const [category, text] of Object.entries(row)) {
      const check = comparePaperCount(semester, category, text, counts[category] || 0);
      if (!check) continue;
      const exception = exempting || exceptionByCategory[category];
      if (exempting) check.met = true;
      if (!check.met && permission) {
        check.met = true;
        check.allowedBy = `PRN permission${permission.orderRef ? ` ${permission.orderRef}` : ''}`;
      } else if (check.met && exception) {
        const standard = comparePaperCount(semester, category, standardRow[category], check.taken);
        if (exempting ? check.shortBy || check.excessBy : standard && !standard.met) check.allowedBy = exception.name;
      }
      checks.push(check);
      if (!check.met) result.violations.push(check);
      else if (check.allowedBy) result.exceptions.push(check);
    }
    if (checks.length > 0) result.semesters.push({ semester, checks, met: checks.every((c) => c.met) });
  }
  result.hasViolation = result.violations.length > 0;
  result.hasException = result.exceptions.length > 0;
  result.exceptionText = result.exceptions
    .map((c) => `S${c.semester} ${c.category} ${c.taken}/${c.required} (${c.allowedBy})`)
    .join('; ');
  result.summaryText = result.violations.map(formatSemesterPaperViolation).join('; ');
  return result;
};

/**
 * Evaluates a single aggregated student object against the active University Profile rules.
 */
export const evaluateStudentFyugpEligibility = (
  student = {},
  customSubjectMap = null,
  customCollegeMap = null,
  rulesConfig = null,
  prnPermissionsMap = null,
  creditWaiver = null // set internally when an exception waives credits; see the end of the exception check
) => {
  const courses = Array.isArray(student.courses) ? student.courses : [];
  const ctx = compileRulesContext(rulesConfig);
  const cfg = ctx.cfg;
  const termNames = Array.isArray(student.programTerms) && student.programTerms.length > 0
    ? student.programTerms
    : courses.map((c) => c.programTermName).filter(Boolean);
  const streamInfo = detectStudentProgrammeStream(termNames, cfg);
  const standardRules = resolveStreamRules(cfg, streamInfo.primaryTag);
  const rules = creditWaiver
    ? {
        ...standardRules,
        FOUNDATION_TOTAL_CREDITS: Math.max(0, standardRules.FOUNDATION_TOTAL_CREDITS - creditWaiver.foundationTotal),
        EXIT_3YR_MIN_CREDITS: Math.max(0, standardRules.EXIT_3YR_MIN_CREDITS - creditWaiver.degreeTotal),
        EXIT_4YR_MIN_CREDITS: Math.max(0, standardRules.EXIT_4YR_MIN_CREDITS - creditWaiver.degreeTotal)
      }
    : standardRules;
  const internshipDueSem = Number.isFinite(Number(rules.INTERNSHIP_DUE_BY_SEMESTER))
    ? Math.max(0, Math.round(Number(rules.INTERNSHIP_DUE_BY_SEMESTER)))
    : ctx.dueBySemester;
  const streamOverride = streamInfo.primaryTag && cfg?.streamOverrides ? cfg.streamOverrides[streamInfo.primaryTag] : null;
  const hasStreamFoundationCrOverride =
    streamOverride && streamOverride.FOUNDATION_COURSE_CREDITS !== undefined;
  const seenCourseCodes = new Set();

  // Initialize dynamic foundation credit, count & course-list maps for all configured categories
  const foundationCredits = {};
  const foundationCounts = {};
  const foundationCoursesByCat = {};
  const foundationCategoriesRaw = ctx.foundationList.map((fc) => {
    foundationCredits[fc.code] = 0;
    foundationCounts[fc.code] = 0;
    foundationCoursesByCat[fc.code] = [];
    const standardMinCredits =
      rules.FOUNDATION_BREAKDOWN?.[fc.code] !== undefined
        ? rules.FOUNDATION_BREAKDOWN[fc.code]
        : fc.minCredits;
    const waivedCredits = Math.min(standardMinCredits, creditWaiver?.byCategory[fc.code] || 0);
    const minCredits = standardMinCredits - waivedCredits;
    const effectiveCourseCredits =
      !hasStreamFoundationCrOverride && fc.courseCredits && fc.courseCredits > 0
        ? fc.courseCredits
        : rules.FOUNDATION_COURSE_CREDITS;
    return {
      code: fc.code,
      label: fc.label,
      minCredits,
      waivedCredits,
      courseCredits: effectiveCourseCredits,
      aliases: fc.aliases || []
    };
  });

  // Track matches for every enabled mandatory course rule (works across Foundation, Discipline & Internship)
  const mandatoryMatchesMap = new Map();
  for (let i = 0; i < ctx.compiledMandatory.length; i++) {
    mandatoryMatchesMap.set(ctx.compiledMandatory[i].id, []);
  }

  let internshipCredits = 0;
  let internshipCompletedBySem5 = false;
  let internshipCount = 0;
  let internshipMarksObtained = 0;
  let internshipMarksMax = 0;
  const internshipCourses = [];

  let sem1to6Credits = 0;
  let sem1to6DisciplineCredits = 0;
  let sem7to8Credits = 0;
  let totalCredits = 0;
  let totalDisciplineCredits = 0;
  let totalDisciplineCourses = 0;
  let honoursProjectCredits = 0;
  const creditsBySemester = {};

  let sem1to6Obtained = 0;
  let sem1to6Max = 0;
  let absentOrFailedCount = 0;
  let markedCoursesCount = 0;
  let noMarksCount = 0;
  const AB_FAIL_RE = /\b(AB|ABSENT|FAIL|FAILED|MP|MALPRACTICE)\b/i;
  const semestersPresent = new Set();

  const discMap = new Map();
  const classifiedCourses = [];

  for (let i = 0; i < courses.length; i++) {
    const course = courses[i];
    const cleanCode = normalizeFyugpCourseCode(course.courseCode);
    const dedupeKey = cleanCode
      ? `CODE:${cleanCode}`
      : `NAME:${String(course.courseName || '').trim().toUpperCase()}||${String(course.programTermName || '').trim().toUpperCase()}`;
    if (seenCourseCodes.has(dedupeKey)) continue;
    seenCourseCodes.add(dedupeKey);

    const info = classifyFyugpCourse(course, customSubjectMap, cfg, streamInfo.primaryTag);
    classifiedCourses.push({ course, info });
    if (info.semester > 0) {
      semestersPresent.add(info.semester);
      creditsBySemester[info.semester] = (creditsBySemester[info.semester] || 0) + info.credits;
    }

    totalCredits += info.credits;
    if (info.isProject) {
      honoursProjectCredits += info.credits;
    }
    if (info.semester >= 7) {
      sem7to8Credits += info.credits;
    } else {
      sem1to6Credits += info.credits;
    }

    const markInfo = computeCourseMarksSummary(course, info, rules);
    if (markInfo.hasMarks) {
      markedCoursesCount += 1;
      if (info.semester <= 6) {
        sem1to6Obtained += markInfo.obtained;
        sem1to6Max += markInfo.max;
      }
    } else {
      noMarksCount += 1;
    }

    const rawEntries = Array.isArray(course.entries) ? course.entries : [];
    const hasAbOrFailRemark = rawEntries.some(
      (en) => AB_FAIL_RE.test(String(en?.remark || '')) || AB_FAIL_RE.test(String(en?.marks || ''))
    );
    if (hasAbOrFailRemark || (markInfo.hasMarks && markInfo.obtained === 0)) {
      absentOrFailedCount += 1;
    }

    // Record mandatory rule matches regardless of course category!
    if (Array.isArray(info.mandatoryMatches) && info.mandatoryMatches.length > 0) {
      for (let m = 0; m < info.mandatoryMatches.length; m++) {
        const mm = info.mandatoryMatches[m];
        const bucket = mandatoryMatchesMap.get(mm.ruleId);
        if (bucket) {
          bucket.push({
            courseCode: course.courseCode || '',
            courseName: course.courseName || '',
            category: info.category,
            reason: mm.reason || mm.ruleName
          });
        }
      }
    }

    if (info.isInternship) {
      const onTime = internshipDueSem === 0 || info.semester === 0 || info.semester <= internshipDueSem;
      internshipCredits += info.credits;
      internshipCount += 1;
      if (onTime) {
        internshipCompletedBySem5 = true;
      }
      if (markInfo.hasMarks) {
        internshipMarksObtained += markInfo.obtained;
        internshipMarksMax += markInfo.max;
      }
      internshipCourses.push({
        courseCode: course.courseCode || '',
        courseName: course.courseName || '',
        semester: info.semester,
        credits: info.credits,
        obtainedMarks: markInfo.hasMarks ? markInfo.obtained : null,
        maxMarks: markInfo.hasMarks ? markInfo.max : null,
        hasMarks: markInfo.hasMarks,
        onTime
      });
      continue;
    }

    if (info.isFoundation) {
      foundationCredits[info.category] = (foundationCredits[info.category] || 0) + info.credits;
      foundationCounts[info.category] = (foundationCounts[info.category] || 0) + 1;
      if (!foundationCoursesByCat[info.category]) foundationCoursesByCat[info.category] = [];
      foundationCoursesByCat[info.category].push({
        courseCode: course.courseCode || '',
        courseName: course.courseName || '',
        semester: info.semester,
        credits: info.credits
      });
      continue;
    }

    totalDisciplineCredits += info.credits;
    totalDisciplineCourses += 1;
    if (info.semester < 7) {
      sem1to6DisciplineCredits += info.credits;
    }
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
        vocationalCredits: 0,
        semesters: new Set()
      };
      discMap.set(info.subjectCode, dRec);
    }
    dRec.credits += info.credits;
    dRec.coursesCount += 1;
    if (info.isVocational) dRec.vocationalCredits += info.credits;
    if (info.category === 'DSC') dRec.dscCount += 1;
    if (info.category === 'DSE') dRec.dseCount += 1;
    if (info.isLevel300Plus) dRec.level300PlusCount += 1;
    if (info.isLevel300To399) dRec.level300To399Credits += info.credits;
    if (info.semester > 0) dRec.semesters.add(info.semester);
  }

  const foundationTotal = Object.values(foundationCredits).reduce((sum, v) => sum + (Number(v) || 0), 0);
  const foundationCoursesCount = Object.values(foundationCounts).reduce((sum, v) => sum + (Number(v) || 0), 0);
  const foundationCategories = foundationCategoriesRaw.map((fc) => {
    const earned = foundationCredits[fc.code] || 0;
    const count = foundationCounts[fc.code] || 0;
    const requiredEarned = Math.min(earned, fc.minCredits);
    const extraCredits = Math.max(0, earned - fc.minCredits);
    const shortfallCredits = Math.max(0, fc.minCredits - earned);
    return {
      ...fc,
      earned,
      count,
      requiredEarned,
      extraCredits,
      shortfallCredits,
      courses: foundationCoursesByCat[fc.code] || []
    };
  });
  const foundationRequiredEarned =
    foundationCategories.length > 0
      ? Math.min(
          rules.FOUNDATION_TOTAL_CREDITS,
          foundationCategories.reduce((sum, fc) => sum + fc.requiredEarned, 0)
        )
      : Math.min(rules.FOUNDATION_TOTAL_CREDITS, foundationTotal);
  const foundationExtraCredits = Math.max(0, foundationTotal - foundationRequiredEarned);
  const foundationShortfallCredits = Math.max(
    foundationCategories.reduce((sum, fc) => sum + fc.shortfallCredits, 0),
    Math.max(0, rules.FOUNDATION_TOTAL_CREDITS - foundationTotal)
  );
  const internshipRequiredEarned =
    rules.INTERNSHIP_REQUIRED === false ? 0 : Math.min(internshipCredits, rules.INTERNSHIP_CREDITS);
  const internshipExtraCredits = Math.max(0, internshipCredits - internshipRequiredEarned);
  const sem1to6EffectiveRequiredCredits = Math.min(
    sem1to6Credits,
    rules.EXIT_3YR_MIN_CREDITS,
    foundationRequiredEarned +
      internshipRequiredEarned +
      Math.min(sem1to6DisciplineCredits, rules.DISCIPLINE_3YR_MIN_CREDITS)
  );
  const sem1to6ExtraCredits = Math.max(0, sem1to6Credits - sem1to6EffectiveRequiredCredits);
  const sem1to6HeadroomCredits = Math.max(0, rules.EXIT_3YR_MAX_CREDITS - sem1to6Credits);
  const sem1to8HeadroomCredits = Math.max(0, rules.EXIT_4YR_MAX_CREDITS - totalCredits);
  const internshipMarksSummary = {
    obtained: internshipMarksObtained,
    max: internshipMarksMax,
    hasMarks: internshipMarksMax > 0
  };

  // Build generalized mandatory course statuses
  const disabledMandatorySet = new Set(Array.isArray(rules.disabledMandatoryRuleIds) ? rules.disabledMandatoryRuleIds : []);
  const mandatoryStatus = ctx.compiledMandatory.map((rule) => {
    const matchedCourses = mandatoryMatchesMap.get(rule.id) || [];
    const exempt =
      disabledMandatorySet.has(rule.id) || (rule.id === 'kks_mdc' && rules.KKS_REQUIRED === false);
    const required = !exempt;
    const met = exempt || matchedCourses.length >= rule.minCourses;
    const neededCourses = exempt ? 0 : Math.max(0, rule.minCourses - matchedCourses.length);
    return {
      id: rule.id,
      name: rule.name,
      enabled: true,
      exempt,
      required,
      met,
      matchedCount: matchedCourses.length,
      minCourses: rule.minCourses,
      neededCourses,
      matchedCourses,
      allowedCategories: Array.isArray(rule.allowedCategories) ? [...rule.allowedCategories] : [],
      appliesToExit: rule.appliesToExit || 'exit3Yr',
      targetSemester: rule.targetSemester || 0,
      clauseLabel: rule.clauseLabel || ''
    };
  });

  const mand3YrRules = mandatoryStatus.filter(
    (ms) => ms.appliesToExit === 'exit3Yr' || ms.appliesToExit === 'both'
  );
  const mand4YrRules = mandatoryStatus.filter(
    (ms) => ms.appliesToExit === 'exit4Yr' || ms.appliesToExit === 'both'
  );
  const missingMandatoryRules = mandatoryStatus.filter((ms) => ms.required && !ms.met);
  const missingMandatory3Yr = mand3YrRules.filter((ms) => ms.required && !ms.met);
  const missingMandatory4Yr = mand4YrRules.filter((ms) => ms.required && !ms.met);
  const allMandatory3YrMet = missingMandatory3Yr.length === 0;
  const allMandatory4YrMet = missingMandatory4Yr.length === 0;

  // Backward-compatible KKS fields
  const kksRuleStatus = mandatoryStatus.find((ms) => ms.id === 'kks_mdc');
  const hasKks = kksRuleStatus
    ? kksRuleStatus.matchedCount >= kksRuleStatus.minCourses
    : allMandatory3YrMet;
  const kksCourses = kksRuleStatus
    ? kksRuleStatus.matchedCourses
    : mand3YrRules.flatMap((ms) => ms.matchedCourses);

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
  const vocationalMinorCredits = disciplines
    .slice(1)
    .reduce((sum, d) => sum + (Number(d.vocationalCredits) || 0), 0);

  // Semester credit-floor check (Clauses 11.4 / 24.2 & Clause 7.5 slow-pace allowance)
  const minSemCr = Number(rules.MIN_SEMESTER_CREDITS) || 0;
  const underloadedSemesters = minSemCr > 0
    ? Object.entries(creditsBySemester)
        .map(([sem, cr]) => ({ semester: Number(sem), credits: Number(cr), minRequired: minSemCr }))
        .filter((s) => s.credits > 0 && s.credits < minSemCr)
        .sort((a, b) => a.semester - b.semester)
    : [];

  // Configurable pathways (respect global pathwayConfig & stream disabledPathwayKeys)
  const disabledPwSet = new Set(Array.isArray(rules.disabledPathwayKeys) ? rules.disabledPathwayKeys : []);
  const isPwEnabled = (key) => cfg.pathwayConfig?.[key]?.enabled !== false && !disabledPwSet.has(key);
  const getPwLabel = (key) => cfg.pathwayConfig?.[key]?.label || DEFAULT_PATHWAY_CONFIG[key].label;
  const hasMinDisciplineTotal = totalDisciplineCredits >= rules.DISCIPLINE_3YR_MIN_CREDITS;

  const makePathway = (key, rawMet, detail) => {
    const enabled = isPwEnabled(key);
    return {
      label: getPwLabel(key),
      enabled,
      met: enabled && rawMet,
      detail: enabled ? detail : 'Disabled in active university/stream rules'
    };
  };

  const pathways = {
    singleMajor: makePathway(
      'singleMajor',
      hasMinDisciplineTotal &&
        majorA.credits >= rules.MAJOR_MIN_CREDITS &&
        majorA.level300PlusCount >= rules.MAJOR_LEVEL_300_PLUS_MIN_COURSES &&
        otherDisciplinesCredits >= rules.SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS,
      `Major (${majorA.subjectCode}): ${majorA.credits}/${rules.MAJOR_MIN_CREDITS} cr, L${ctx.level300Min}+: ${majorA.level300PlusCount}/${rules.MAJOR_LEVEL_300_PLUS_MIN_COURSES}, Other: ${otherDisciplinesCredits}/${rules.SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS} cr`
    ),
    majorWithMinor: makePathway(
      'majorWithMinor',
      hasMinDisciplineTotal &&
        majorA.credits >= rules.MAJOR_MIN_CREDITS &&
        majorB.credits >= rules.MINOR_MIN_CREDITS,
      `Major (${majorA.subjectCode}): ${majorA.credits}/${rules.MAJOR_MIN_CREDITS} cr + Minor (${majorB.subjectCode}): ${majorB.credits}/${rules.MINOR_MIN_CREDITS} cr`
    ),
    majorWithVocationalMinor: makePathway(
      'majorWithVocationalMinor',
      hasMinDisciplineTotal &&
        majorA.credits >= rules.MAJOR_MIN_CREDITS &&
        vocationalMinorCredits >= (rules.VOCATIONAL_MINOR_MIN_CREDITS ?? rules.MINOR_MIN_CREDITS),
      `Major (${majorA.subjectCode}): ${majorA.credits}/${rules.MAJOR_MIN_CREDITS} cr + Vocational Minor: ${vocationalMinorCredits}/${rules.VOCATIONAL_MINOR_MIN_CREDITS ?? rules.MINOR_MIN_CREDITS} cr`
    ),
    majorWithMultipleDisciplines: makePathway(
      'majorWithMultipleDisciplines',
      hasMinDisciplineTotal &&
        majorA.credits >= rules.MAJOR_MIN_CREDITS &&
        majorB.credits >= rules.MULTI_DISC_EACH_MINOR_CREDITS &&
        thirdDisc.credits >= rules.MULTI_DISC_EACH_MINOR_CREDITS,
      `Major (${majorA.subjectCode}): ${majorA.credits}/${rules.MAJOR_MIN_CREDITS} cr + 2 Disciplines (${majorB.subjectCode}: ${majorB.credits}/${rules.MULTI_DISC_EACH_MINOR_CREDITS}, ${thirdDisc.subjectCode}: ${thirdDisc.credits}/${rules.MULTI_DISC_EACH_MINOR_CREDITS})`
    ),
    doubleMajor: makePathway(
      'doubleMajor',
      hasMinDisciplineTotal &&
        majorA.credits >= rules.MAJOR_MIN_CREDITS &&
        majorB.credits >= rules.DOUBLE_MAJOR_B_MIN_CREDITS,
      `Major A (${majorA.subjectCode}): ${majorA.credits}/${rules.MAJOR_MIN_CREDITS} cr + Major B (${majorB.subjectCode}): ${majorB.credits}/${rules.DOUBLE_MAJOR_B_MIN_CREDITS} cr`
    ),
    multidisciplinary: makePathway(
      'multidisciplinary',
      totalDisciplineCredits + internshipCredits >= rules.MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP &&
        disciplines.length >= 2,
      `Combined Discipline + Internship: ${totalDisciplineCredits + internshipCredits}/${rules.MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP} cr across ${disciplines.length} discipline(s)`
    )
  };

  // Custom University-Defined Pathways
  const customPathwayDefs = Array.isArray(cfg.customPathways) ? cfg.customPathways : [];
  for (let i = 0; i < customPathwayDefs.length; i++) {
    const cp = customPathwayDefs[i];
    if (!cp || !cp.id) continue;
    const enabled = cp.enabled !== false && !disabledPwSet.has(cp.id);
    const pool = cp.includeInternship ? totalDisciplineCredits + internshipCredits : totalDisciplineCredits;
    const rawMet =
      pool >= cp.minDisciplineTotal &&
      majorA.credits >= cp.minMajorACredits &&
      majorA.level300PlusCount >= cp.minMajorALevel300 &&
      majorB.credits >= cp.minMajorBCredits &&
      thirdDisc.credits >= cp.minThirdDiscCredits &&
      otherDisciplinesCredits >= cp.minOtherDiscCredits &&
      disciplines.length >= cp.minDistinctDisciplines;
    const parts = [];
    if (cp.minDisciplineTotal > 0) parts.push(`Total${cp.includeInternship ? '+Int' : ''}: ${pool}/${cp.minDisciplineTotal} cr`);
    if (cp.minMajorACredits > 0) parts.push(`1st (${majorA.subjectCode}): ${majorA.credits}/${cp.minMajorACredits} cr`);
    if (cp.minMajorALevel300 > 0) parts.push(`L${ctx.level300Min}+: ${majorA.level300PlusCount}/${cp.minMajorALevel300}`);
    if (cp.minMajorBCredits > 0) parts.push(`2nd (${majorB.subjectCode}): ${majorB.credits}/${cp.minMajorBCredits} cr`);
    if (cp.minThirdDiscCredits > 0) parts.push(`3rd (${thirdDisc.subjectCode}): ${thirdDisc.credits}/${cp.minThirdDiscCredits} cr`);
    if (cp.minOtherDiscCredits > 0) parts.push(`Other: ${otherDisciplinesCredits}/${cp.minOtherDiscCredits} cr`);
    if (cp.minDistinctDisciplines > 1) parts.push(`Subjects: ${disciplines.length}/${cp.minDistinctDisciplines}`);
    pathways[cp.id] = {
      label: cp.label,
      enabled,
      met: enabled && rawMet,
      isCustom: true,
      detail: enabled ? (parts.join(' · ') || 'Custom pathway rule') : 'Disabled in active university/stream rules'
    };
  }

  const matchedPathways = Object.values(pathways)
    .filter((p) => p.enabled && p.met)
    .map((p) => p.label);

  const firstMatchedCustomKey = customPathwayDefs.find((cp) => pathways[cp.id]?.met)?.id || '';
  let currentPathwayKey = 'none';
  let detectedPathway = 'In Progress';
  const isPathwayCompleted = matchedPathways.length > 0;

  if (pathways.doubleMajor.met) {
    currentPathwayKey = 'doubleMajor';
    detectedPathway = pathways.doubleMajor.label;
  } else if (pathways.majorWithMultipleDisciplines.met) {
    currentPathwayKey = 'majorWithMultipleDisciplines';
    detectedPathway = pathways.majorWithMultipleDisciplines.label;
  } else if (pathways.majorWithVocationalMinor.met) {
    currentPathwayKey = 'majorWithVocationalMinor';
    detectedPathway = pathways.majorWithVocationalMinor.label;
  } else if (pathways.majorWithMinor.met) {
    currentPathwayKey = 'majorWithMinor';
    detectedPathway = pathways.majorWithMinor.label;
  } else if (pathways.singleMajor.met) {
    currentPathwayKey = 'singleMajor';
    detectedPathway = pathways.singleMajor.label;
  } else if (pathways.multidisciplinary.met) {
    currentPathwayKey = 'multidisciplinary';
    detectedPathway = pathways.multidisciplinary.label;
  } else if (firstMatchedCustomKey) {
    currentPathwayKey = firstMatchedCustomKey;
    detectedPathway = pathways[firstMatchedCustomKey].label;
  } else if (majorA.credits > 0) {
    const termCombined = (Array.isArray(student.programTerms) ? student.programTerms.join(' ') : '').toUpperCase();
    const isExplicitMultidiscTerm = /MULTIDISCIPLINARY|INTERDISCIPLINARY/.test(termCombined);
    const isBalancedMultiDisc =
      disciplines.length >= 3 &&
      majorA.credits - majorB.credits <= rules.IN_PROGRESS_BALANCED_MULTIDISC_MAX_GAP &&
      majorB.credits - thirdDisc.credits <= rules.IN_PROGRESS_BALANCED_MULTIDISC_MAX_GAP;

    if (pathways.multidisciplinary.enabled && (isExplicitMultidiscTerm || isBalancedMultiDisc)) {
      currentPathwayKey = 'multidisciplinary';
      detectedPathway = `${pathways.multidisciplinary.label} (In Progress)`;
    } else if (
      pathways.doubleMajor.enabled &&
      (majorB.credits >= rules.IN_PROGRESS_DOUBLE_MAJOR_MIN_B ||
        (majorB.credits >= rules.IN_PROGRESS_DOUBLE_MAJOR_RATIO_MIN_B &&
          majorB.credits >= majorA.credits * rules.IN_PROGRESS_DOUBLE_MAJOR_RATIO))
    ) {
      currentPathwayKey = 'doubleMajor';
      detectedPathway = `${pathways.doubleMajor.label} (In Progress)`;
    } else if (
      pathways.majorWithMultipleDisciplines.enabled &&
      disciplines.length >= 3 &&
      majorB.credits >= rules.IN_PROGRESS_MULTI_DISC_MIN_EACH_MINOR &&
      thirdDisc.credits >= rules.IN_PROGRESS_MULTI_DISC_MIN_EACH_MINOR
    ) {
      currentPathwayKey = 'majorWithMultipleDisciplines';
      detectedPathway = `${pathways.majorWithMultipleDisciplines.label} (In Progress)`;
    } else if (pathways.majorWithMinor.enabled && majorB.credits >= rules.IN_PROGRESS_MINOR_MIN_B) {
      currentPathwayKey = 'majorWithMinor';
      detectedPathway = `${pathways.majorWithMinor.label} (In Progress)`;
    } else if (pathways.singleMajor.enabled) {
      currentPathwayKey = 'singleMajor';
      detectedPathway = `${pathways.singleMajor.label} (In Progress)`;
    } else {
      const firstEnabledKey = Object.keys(pathways).find((k) => pathways[k].enabled);
      if (firstEnabledKey) {
        currentPathwayKey = firstEnabledKey;
        detectedPathway = `${pathways[firstEnabledKey].label} (In Progress)`;
      }
    }
  }

  // 1. 3-Year UG Degree Exit Check (After Semester 6)
  const exit3YrDeficits = [];
  if (sem1to6Credits < rules.EXIT_3YR_MIN_CREDITS) {
    exit3YrDeficits.push(`Total Sem 1–6 credits: ${sem1to6Credits}/${rules.EXIT_3YR_MIN_CREDITS} cr`);
  }

  let hasComponentFoundationDeficit = false;
  for (let i = 0; i < foundationCategories.length; i++) {
    const fc = foundationCategories[i];
    const earned = foundationCredits[fc.code] || 0;
    if (earned < fc.minCredits) {
      hasComponentFoundationDeficit = true;
      exit3YrDeficits.push(`${fc.code}: ${earned}/${fc.minCredits} cr`);
    }
  }
  if (!hasComponentFoundationDeficit && foundationTotal < rules.FOUNDATION_TOTAL_CREDITS) {
    exit3YrDeficits.push(`Foundation Total: ${foundationTotal}/${rules.FOUNDATION_TOTAL_CREDITS} cr`);
  }

  // Generalized mandatory course deficits for 3-Yr exit
  for (let i = 0; i < missingMandatory3Yr.length; i++) {
    const ms = missingMandatory3Yr[i];
    if (ms.id === 'kks_mdc') {
      exit3YrDeficits.push('Missing mandatory Kerala Knowledge System (MDC)');
    } else {
      const scopeLabel = ms.allowedCategories.length > 0 ? ms.allowedCategories.join('/') : 'Any';
      exit3YrDeficits.push(`Missing mandatory ${ms.name} (${scopeLabel}): ${ms.matchedCount}/${ms.minCourses}`);
    }
  }

  if (rules.INTERNSHIP_REQUIRED !== false && internshipCredits < rules.INTERNSHIP_CREDITS) {
    exit3YrDeficits.push(
      `Internship: ${internshipCredits}/${rules.INTERNSHIP_CREDITS} cr${internshipDueSem > 0 ? ` (mandatory by Sem ${internshipDueSem})` : ' (mandatory)'}`
    );
  } else if (
    rules.INTERNSHIP_REQUIRED !== false &&
    rules.INTERNSHIP_DEADLINE_STRICT === true &&
    internshipDueSem > 0 &&
    !internshipCompletedBySem5
  ) {
    exit3YrDeficits.push(`Internship completed after Sem ${internshipDueSem} deadline`);
  }
  if (totalDisciplineCredits < rules.DISCIPLINE_3YR_MIN_CREDITS) {
    exit3YrDeficits.push(`Discipline Pathway: ${totalDisciplineCredits}/${rules.DISCIPLINE_3YR_MIN_CREDITS} cr`);
  } else if (matchedPathways.length === 0) {
    exit3YrDeficits.push('No complete 3-Year Discipline Pathway satisfied yet');
  }

  const transferInfo = analyzeStudentTransfers(student, customCollegeMap, customSubjectMap);
  const courseRestrictions = evaluateStudentCourseRestrictions(
    student,
    classifiedCourses,
    transferInfo,
    cfg,
    prnPermissionsMap,
    majorA?.subjectCode !== '-' ? majorA.subjectCode : '',
    customSubjectMap,
    streamInfo.primaryTag
  );

  const admissionYear =
    inferAdmissionYearFromPrn(student.prn) ||
    transferInfo.admissionYearFromSeat ||
    streamInfo.admissionYearFromTerm;
  const semesterPaperStatus = evaluateSemesterPaperRules(
    classifiedCourses,
    cfg,
    streamInfo.primaryTag,
    {
      prn: student.prn,
      admissionYear,
      programmeCode: String(transferInfo.currentSeatProgrammeCode || majorA.subjectCode || '').trim().toUpperCase(),
      situations: [
        transferInfo.hasProgrammeChange && 'programme_change',
        transferInfo.hasCollegeTransfer && 'college_transfer',
        currentPathwayKey === 'doubleMajor' && 'double_major'
      ].filter(Boolean)
    },
    prnPermissionsMap
  );
  if (!creditWaiver && Object.keys(semesterPaperStatus.waivedPapers).length > 0) {
    const byCategory = {};
    let foundationWaived = 0;
    let degreeWaived = 0;
    for (const fc of foundationCategories) {
      const credits = Math.min(fc.minCredits, (semesterPaperStatus.waivedPapers[fc.code] || 0) * fc.courseCredits);
      if (credits <= 0) continue;
      byCategory[fc.code] = credits;
      foundationWaived += credits;
      degreeWaived += Math.min(credits, (semesterPaperStatus.waivedDegreePapers[fc.code] || 0) * fc.courseCredits);
    }
    // Every target below depends on the credit rules, so evaluate again with the lowered ones
    if (foundationWaived > 0) {
      return evaluateStudentFyugpEligibility(student, customSubjectMap, customCollegeMap, rulesConfig, prnPermissionsMap, {
        byCategory,
        foundationTotal: foundationWaived,
        degreeTotal: degreeWaived
      });
    }
  }
  const creditWaiverText = creditWaiver
    ? `${Object.entries(creditWaiver.byCategory).map(([code, cr]) => `${cr} ${code} cr`).join(', ')} waived${creditWaiver.degreeTotal > 0 ? ` (degree total also lowered by ${creditWaiver.degreeTotal} cr)` : ''}`
    : '';
  const blockingPaperViolations = semesterPaperStatus.blocksExit ? semesterPaperStatus.violations : [];
  const paperViolations3Yr = blockingPaperViolations.filter((v) => v.semester <= 6);
  const paperViolations4Yr = blockingPaperViolations.filter((v) => v.semester > 6);
  if (paperViolations3Yr.length > 0) {
    exit3YrDeficits.push(`Semester paper count: ${paperViolations3Yr.map(formatSemesterPaperViolation).join(', ')}`);
  }

  const enable3YrExit = rules.ENABLE_3YR_EXIT !== false;
  if (courseRestrictions.blocksExitViolation) {
    const blockingCodes = Array.from(
      new Set(
        courseRestrictions.blockingFlags.flatMap((f) =>
          (f.flaggedCourses || []).map((fc) => fc.courseCode).filter(Boolean)
        )
      )
    );
    exit3YrDeficits.push(
      `Restricted paper violation (no University permission): ${blockingCodes.join(', ') || 'See Restriction Flags'}`
    );
  }
  const exit3YrExceedsMax = sem1to6Credits > rules.EXIT_3YR_MAX_CREDITS;
  const exit3YrEligible = enable3YrExit && exit3YrDeficits.length === 0 && !exit3YrExceedsMax;

  // 2. 4-Year UG Degree Exit Check (toggleable via ENABLE_4YR_EXIT)
  const enable4YrExit = rules.ENABLE_4YR_EXIT !== false;
  const enableHonoursEntry = rules.ENABLE_HONOURS_ENTRY !== false;
  const enableResearchEntry = rules.ENABLE_RESEARCH_ENTRY !== false;

  const exit4YrDeficits = [];
  const major4YrMin = Number(rules.MAJOR_4YR_MIN_CREDITS) || 0;
  const projectMin = Number(rules.HONOURS_PROJECT_MIN_CREDITS) || 0;
  const major4YrMet = major4YrMin === 0 || majorA.credits >= major4YrMin;
  const minor4YrMet = (Number(rules.MINOR_4YR_MIN_CREDITS) || 0) === 0 || majorB.credits >= rules.MINOR_4YR_MIN_CREDITS;
  const vocationalMinor4YrMet =
    (Number(rules.VOCATIONAL_MINOR_4YR_MIN_CREDITS) || 0) === 0 ||
    vocationalMinorCredits >= rules.VOCATIONAL_MINOR_4YR_MIN_CREDITS;
  const projectRequirementMet = projectMin === 0 || honoursProjectCredits >= projectMin;
  const doubleMajorBBridgeCredits = majorB.level300To399Credits || 0;
  const doubleMajorBBridgeMet = doubleMajorBBridgeCredits >= (rules.DOUBLE_MAJOR_B_HONOURS_BRIDGE_CREDITS ?? 14);

  if (enable4YrExit) {
    if (totalCredits < rules.EXIT_4YR_MIN_CREDITS) {
      exit4YrDeficits.push(`Total credits: ${totalCredits}/${rules.EXIT_4YR_MIN_CREDITS} cr`);
    }
    if (sem1to6Credits < rules.EXIT_3YR_MIN_CREDITS) {
      exit4YrDeficits.push(`Sem 1–6 prerequisite: ${sem1to6Credits}/${rules.EXIT_3YR_MIN_CREDITS} cr`);
    }
    if (sem7to8Credits < rules.EXIT_4YR_SEM78_CREDITS && totalCredits < rules.EXIT_4YR_MIN_CREDITS) {
      exit4YrDeficits.push(`Sem 7–8 credits: ${sem7to8Credits}/${rules.EXIT_4YR_SEM78_CREDITS} cr`);
    }
    if (major4YrMin > 0 && (totalCredits >= rules.EXIT_4YR_MIN_CREDITS || sem7to8Credits > 0) && !major4YrMet) {
      exit4YrDeficits.push(`4-Yr Major (${majorA.subjectCode}): ${majorA.credits}/${major4YrMin} cr`);
    }
    if (rules.REQUIRE_HONOURS_PROJECT_FOR_4YR === true && !projectRequirementMet) {
      exit4YrDeficits.push(`Honours/Research Project: ${honoursProjectCredits}/${projectMin} cr`);
    }
    for (let i = 0; i < missingMandatory4Yr.length; i++) {
      const ms = missingMandatory4Yr[i];
      const scopeLabel = ms.allowedCategories.length > 0 ? ms.allowedCategories.join('/') : 'Any';
      exit4YrDeficits.push(`Missing mandatory ${ms.name} (${scopeLabel}): ${ms.matchedCount}/${ms.minCourses}`);
    }
  }
  if (enable4YrExit && paperViolations4Yr.length > 0) {
    exit4YrDeficits.push(`Semester paper count: ${paperViolations4Yr.map(formatSemesterPaperViolation).join(', ')}`);
  }
  const exit4YrExceedsMax = enable4YrExit && totalCredits > rules.EXIT_4YR_MAX_CREDITS;
  const exit4YrEligible =
    enable4YrExit &&
    exit3YrEligible &&
    allMandatory4YrMet &&
    paperViolations4Yr.length === 0 &&
    major4YrMet &&
    (!rules.REQUIRE_HONOURS_PROJECT_FOR_4YR || projectRequirementMet) &&
    totalCredits >= rules.EXIT_4YR_MIN_CREDITS &&
    !exit4YrExceedsMax;
  if (enable4YrExit && !exit3YrEligible && exit4YrDeficits.length === 0) {
    exit4YrDeficits.push('3-Year Exit criteria not yet satisfied');
  }

  const maxCompletionYear = admissionYear ? admissionYear + rules.MAX_YEARS_DURATION : null;
  const maxSemesterReached = semestersPresent.size > 0 ? Math.max(...Array.from(semestersPresent)) : 0;

  // Clause 7.3 Fast-Track (N - 1) & Clause 7.5 Slow-Pace / Slow Learners (N + 2)
  const fastTrack3YrSem = rules.FAST_TRACK_3YR_SEMESTERS ?? 5;
  const fastTrack4YrSem = rules.FAST_TRACK_4YR_SEMESTERS ?? rules.FAST_TRACK_SEMESTERS ?? 7;
  const slowPace3YrMaxSem = rules.SLOW_PACE_3YR_MAX_SEMESTERS ?? 8;
  const slowPace4YrMaxSem = rules.SLOW_PACE_4YR_MAX_SEMESTERS ?? 10;

  const fastTrack3YrEligible =
    exit3YrEligible && maxSemesterReached > 0 && maxSemesterReached <= fastTrack3YrSem;
  const fastTrackEligible =
    enable4YrExit &&
    exit4YrEligible &&
    maxSemesterReached > 0 &&
    maxSemesterReached <= fastTrack4YrSem;
  const standard3YrSem = rules.STANDARD_3YR_SEMESTERS ?? 6;
  const standard4YrSem = rules.STANDARD_4YR_SEMESTERS ?? 8;
  const slowPace3YrMode = maxSemesterReached > standard3YrSem && maxSemesterReached <= slowPace3YrMaxSem;
  const slowPace4YrMode = maxSemesterReached > standard4YrSem && maxSemesterReached <= slowPace4YrMaxSem;
  const withinSlowPace3Yr = maxSemesterReached <= slowPace3YrMaxSem;
  const withinSlowPace4Yr = maxSemesterReached <= slowPace4YrMaxSem;

  // 3. 4th-Year Entry A: 4-Year UG Honours
  const foundationComponentsMet =
    foundationTotal >= rules.FOUNDATION_TOTAL_CREDITS &&
    !hasComponentFoundationDeficit &&
    allMandatory3YrMet;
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
  const doubleMajorLabel = rules.DOUBLE_MAJOR_RULE_LABEL || 'Clause 14.4';
  const doubleMajorClause14_4Note = isDoubleMajor
    ? `${doubleMajorLabel}: Double Major (${majorA.subjectLabel} + ${majorB.subjectLabel}) does not extend to 4th year. Choose ${majorA.subjectLabel} for Honours directly, or choose ${majorB.subjectLabel} and earn +${rules.DOUBLE_MAJOR_B_HONOURS_BRIDGE_CREDITS} bridge credits at Level ${ctx.level300Min}–${ctx.level300Min + 99} in ${majorB.subjectCode} during 4th year.`
    : '';

  // Assign Major / Minor roles to each discipline
  const disciplineRoleByCode = {};
  if (disciplines.length > 0) {
    if (isDoubleMajor || currentPathwayKey === 'doubleMajor') {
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
  const detectedMinors = isDoubleMajor || currentPathwayKey === 'doubleMajor'
    ? []
    : disciplines.slice(1).filter((d) => d.role === 'Minor' || d.role === 'Minor 1' || d.role === 'Minor 2');
  const primaryMinor = detectedMinors[0] || emptyDisc;
  const secondaryMinor = detectedMinors[1] || emptyDisc;

  // 4. 4th-Year Entry B: 4-Year UG Honours with Research
  const cumulativePercent = sem1to6Max > 0 ? Number(((sem1to6Obtained / sem1to6Max) * 100).toFixed(2)) : null;
  const cgpaScale = Number(rules.CGPA_SCALE) > 0 ? Number(rules.CGPA_SCALE) : 10;
  const estimatedCgpa = cumulativePercent !== null ? Number(((cumulativePercent / 100) * cgpaScale).toFixed(2)) : null;
  const clause3_10Met =
    cumulativePercent !== null &&
    cumulativePercent >= rules.RESEARCH_MIN_PERCENT &&
    estimatedCgpa !== null &&
    estimatedCgpa >= rules.RESEARCH_MIN_CGPA;
  const honoursWithResearchAcademicEligible = enableResearchEntry && clause10_3_1Met && clause3_10Met;

  // 5. Dynamic Semester / Exit Course Selection Planner
  const discCourseCr = rules.DISCIPLINE_COURSE_CREDITS || 4;
  const internshipRequired = rules.INTERNSHIP_REQUIRED !== false;

  const singleCatMandatoryCoveredIds = new Set();
  const foundationNeeds = foundationCategories.map((fc) => {
    const current = foundationCredits[fc.code] || 0;
    const catCr = fc.courseCredits > 0 ? fc.courseCredits : rules.FOUNDATION_COURSE_CREDITS || 3;
    const targetingRules = missingMandatory3Yr.filter(
      (ms) => ms.allowedCategories.length === 1 && ms.allowedCategories[0] === fc.code
    );
    let mandatoryExtraCr = 0;
    const notes = [];
    for (let j = 0; j < targetingRules.length; j++) {
      const tr = targetingRules[j];
      singleCatMandatoryCoveredIds.add(tr.id);
      mandatoryExtraCr = Math.max(mandatoryExtraCr, tr.neededCourses * catCr);
      notes.push(
        tr.id === 'kks_mdc'
          ? 'Include 1 mandatory KKS (MDC 3)'
          : `Include ${tr.neededCourses} mandatory ${tr.name}`
      );
    }
    const neededCredits = Math.max(0, fc.minCredits - current, mandatoryExtraCr);
    return {
      key: fc.code,
      label: fc.code,
      fullLabel: fc.label,
      current,
      target: fc.minCredits,
      neededCredits,
      neededCourses: neededCredits > 0 ? Math.ceil(neededCredits / catCr) : 0,
      note: notes.join('; ')
    };
  });

  // Unmet mandatory rules not pinned to a single foundation category (e.g. ANY category, multi-category, or DSC)
  const crossCategoryMandatoryNeeds = missingMandatory3Yr.filter(
    (ms) => !singleCatMandatoryCoveredIds.has(ms.id)
  );

  const componentDeficitSum = foundationNeeds.reduce((sum, f) => sum + f.neededCredits, 0);
  const foundationNeededTotal = Math.max(
    componentDeficitSum,
    Math.max(0, rules.FOUNDATION_TOTAL_CREDITS - foundationTotal)
  );
  const internshipNeededCredits = internshipRequired
    ? Math.max(0, rules.INTERNSHIP_CREDITS - internshipCredits)
    : 0;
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
      neededCourses: neededCredits > 0 ? Math.ceil(neededCredits / discCourseCr) : 0,
      extraNote
    };
  };

  const formatPlanSummary = (subjectNeeds = [], met = false) => {
    if (met && baseNonDiscNeeded === 0 && crossCategoryMandatoryNeeds.length === 0) {
      return 'All criteria satisfied ✓';
    }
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
        parts.push(`${fn.neededCredits} cr ${fn.label}${fn.note ? ` (${fn.note})` : ''}`);
      }
    }
    for (let i = 0; i < crossCategoryMandatoryNeeds.length; i++) {
      const cm = crossCategoryMandatoryNeeds[i];
      const scope = cm.allowedCategories.length > 0 ? cm.allowedCategories.join('/') : 'Any';
      parts.push(`${cm.neededCourses} mandatory ${cm.name} (${scope})`);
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
      l300Deficit > 0 ? `incl. ${l300Deficit} L${ctx.level300Min}+` : ''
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

  const buildPathwayPlan = (key, subjectNeeds) => {
    const label = getPwLabel(key);
    const met = pathways[key].met;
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

  const customPathwayPlans = customPathwayDefs
    .filter((cp) => pathways[cp.id]?.enabled)
    .map((cp) => {
      const needs = [];
      if (cp.minMajorACredits > 0) {
        const l300Short = Math.max(0, cp.minMajorALevel300 - majorA.level300PlusCount);
        needs.push(
          makeSubjectNeed(
            '1st Discipline',
            majorA.subjectCode,
            majorLabel,
            majorA.credits,
            cp.minMajorACredits,
            l300Short > 0 ? `incl. ${l300Short} L${ctx.level300Min}+` : ''
          )
        );
      }
      if (cp.minMajorBCredits > 0) {
        needs.push(makeSubjectNeed('2nd Discipline', majorB.subjectCode, minor1Label, majorB.credits, cp.minMajorBCredits));
      }
      if (cp.minThirdDiscCredits > 0) {
        needs.push(makeSubjectNeed('3rd Discipline', thirdDisc.subjectCode, minor2Label, thirdDisc.credits, cp.minThirdDiscCredits));
      }
      if (cp.minOtherDiscCredits > 0) {
        needs.push(makeSubjectNeed('Other Disciplines', 'OTHER', 'Other Discipline(s)', otherDisciplinesCredits, cp.minOtherDiscCredits));
      }
      if (needs.length === 0 && cp.minDisciplineTotal > 0) {
        const pool = cp.includeInternship ? totalDisciplineCredits + internshipCredits : totalDisciplineCredits;
        needs.push(
          makeSubjectNeed(
            cp.includeInternship ? 'Combined Disciplines + Internship' : 'Combined Disciplines',
            'DISC',
            cp.includeInternship ? `Disciplines (+ ${rules.INTERNSHIP_CREDITS} cr Internship)` : 'Constituent Disciplines',
            pool,
            cp.minDisciplineTotal
          )
        );
      }
      const met = pathways[cp.id].met;
      const pool = cp.includeInternship ? totalDisciplineCredits + internshipCredits : totalDisciplineCredits;
      const subjectNeedsSum = needs.reduce((s, n) => s + n.neededCredits, 0);
      const disciplineNeededCredits = Math.max(subjectNeedsSum, Math.max(0, cp.minDisciplineTotal - pool));
      const totalAdditionalCredits = Math.max(
        disciplineNeededCredits + baseNonDiscNeeded,
        Math.max(0, rules.EXIT_3YR_MIN_CREDITS - sem1to6Credits)
      );
      return {
        key: cp.id,
        label: cp.label,
        isCustom: true,
        met,
        disciplineNeededCredits,
        totalAdditionalCredits,
        subjectNeeds: needs,
        summaryText: formatPlanSummary(needs, met),
        isClosest: false
      };
    });

  const majorWithVocMinorNeeds = [
    makeSubjectNeed('Major', majorA.subjectCode, majorLabel, majorA.credits, rules.MAJOR_MIN_CREDITS),
    makeSubjectNeed('Vocational Minor', 'VOC', 'Vocational Minor Courses', vocationalMinorCredits, rules.VOCATIONAL_MINOR_MIN_CREDITS ?? rules.MINOR_MIN_CREDITS)
  ];

  const pathwayPlans = [
    pathways.singleMajor.enabled ? buildPathwayPlan('singleMajor', singleMajorNeeds) : null,
    pathways.majorWithMinor.enabled ? buildPathwayPlan('majorWithMinor', majorWithMinorNeeds) : null,
    pathways.majorWithVocationalMinor.enabled ? buildPathwayPlan('majorWithVocationalMinor', majorWithVocMinorNeeds) : null,
    pathways.majorWithMultipleDisciplines.enabled ? buildPathwayPlan('majorWithMultipleDisciplines', majorMultiDiscNeeds) : null,
    pathways.doubleMajor.enabled ? buildPathwayPlan('doubleMajor', doubleMajorNeeds) : null,
    pathways.multidisciplinary.enabled ? buildPathwayPlan('multidisciplinary', multidiscNeeds) : null,
    ...customPathwayPlans
  ]
    .filter(Boolean)
    .sort((a, b) => {
      if (a.met !== b.met) return a.met ? -1 : 1;
      return a.totalAdditionalCredits - b.totalAdditionalCredits;
    });

  if (pathwayPlans.length > 0) {
    pathwayPlans[0].isClosest = true;
  }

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
    mandatoryNeeds: missingMandatory3Yr,
    internshipNeededCredits,
    pathwayPlans,
    closestPathway,
    secondaryMinorOptions,
    recommendedActionLine
  };

  return {
    profileId: cfg.id,
    universityName: cfg.universityName,
    schemeName: cfg.schemeName,
    programmeTag: streamInfo.primaryTag,
    programmeTags: streamInfo.tags,
    transferInfo,
    courseRestrictions,
    semesterPaperStatus,
    creditWaiverText,
    totalCredits,
    sem1to6Credits,
    sem1to6EffectiveRequiredCredits,
    sem1to6ExtraCredits,
    sem1to6HeadroomCredits,
    sem1to8HeadroomCredits,
    sem7to8Credits,
    foundationTotal,
    foundationCoursesCount,
    foundationRequiredEarned,
    foundationExtraCredits,
    foundationShortfallCredits,
    foundationCategories,
    foundationCredits,
    foundationCounts,
    mandatoryStatus,
    allMandatory3YrMet,
    allMandatory4YrMet,
    missingMandatoryRules,
    hasKks,
    kksCourses,
    internshipCredits,
    internshipRequiredEarned,
    internshipExtraCredits,
    internshipCount,
    internshipCompletedBySem5,
    internshipCourses,
    internshipMarksSummary,
    absentOrFailedCount,
    markedCoursesCount,
    noMarksCount,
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
    creditsBySemester,
    underloadedSemesters,
    vocationalMinorCredits,
    honoursProjectCredits,
    appliedRules: rules,
    standardRules,
    coursePrefixHint:
      Array.isArray(cfg.courseClassification?.universityPrefixes) &&
      cfg.courseClassification.universityPrefixes.length > 0
        ? cfg.courseClassification.universityPrefixes[0]
        : 'XX',
    level300Min: ctx.level300Min,
    internshipDueBySemester: internshipDueSem,
    internshipDeadlineStrict: rules.INTERNSHIP_DEADLINE_STRICT === true,
    hasCustomStreamOverride: Boolean(
      cfg?.streamOverrides?.[streamInfo.primaryTag] &&
        Object.keys(cfg.streamOverrides[streamInfo.primaryTag]).length > 0
    ),
    exit3Yr: {
      enabled: enable3YrExit,
      eligible: exit3YrEligible,
      exceedsMax: exit3YrExceedsMax,
      fastTrackEligible: fastTrack3YrEligible,
      slowPaceMode: slowPace3YrMode,
      withinSlowPaceLimit: withinSlowPace3Yr,
      creditsRemaining: Math.max(0, rules.EXIT_3YR_MIN_CREDITS - sem1to6Credits),
      deficits: exit3YrDeficits
    },
    exit4Yr: {
      enabled: enable4YrExit,
      eligible: exit4YrEligible,
      exceedsMax: exit4YrExceedsMax,
      creditsRemaining: Math.max(0, rules.EXIT_4YR_MIN_CREDITS - totalCredits),
      fastTrackEligible,
      slowPaceMode: slowPace4YrMode,
      withinSlowPaceLimit: withinSlowPace4Yr,
      major4YrMet,
      minor4YrMet,
      vocationalMinor4YrMet,
      projectCredits: honoursProjectCredits,
      projectRequirementMet,
      doubleMajorBBridgeCredits,
      doubleMajorBBridgeMet,
      deficits: exit4YrDeficits
    },
    honoursEntry: {
      enabled: enableHonoursEntry,
      eligible: enableHonoursEntry && clause10_3_1Met,
      clause10_3_1Met,
      ruleLabel: rules.HONOURS_RULE_LABEL || 'Clause 10.3.1',
      doubleMajorRestriction: isDoubleMajor,
      clause14_4Note: doubleMajorClause14_4Note
    },
    honoursResearchEntry: {
      enabled: enableResearchEntry,
      eligible: honoursWithResearchAcademicEligible,
      clause10_3_1Met,
      clause3_10Met,
      ruleLabel: rules.RESEARCH_SCORE_RULE_LABEL || 'Clause 3.10',
      clause3_9Note:
        rules.RESEARCH_DEPT_NOTE ||
        'Clause 3.9: Offering department must be a recognized research department or have ≥ 2 PhD faculty (subject to seat capacity).',
      clause3_11Note:
        rules.RESEARCH_MENTOR_NOTE ||
        'Clause 3.11: Student must be mentored by a faculty member holding a PhD.'
    },
    exitPlanner
  };
};
