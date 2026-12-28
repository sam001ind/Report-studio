import { DEFAULT_BASE_RULES, GRADE_BANDS } from '../data/fyugpRulesConfig.js';

/**
 * Works out one course result (pass / fail / absent / pending) from its mark rows.
 *
 * Kannur FYUGP Regulations: 18.9.15 (30% in total ESE and 35% in CCA + ESE), the pass minimum order
 * (a fractional minimum is rounded up), 22.2 (grades), 22.3 (re-appearance; CCA is carried forward and
 * the better ESE is kept) and 22.5 (attending both CCA and ESE is compulsory).
 */

const MARKS_PER_CREDIT = 25; // Clause 20: one credit corresponds to 25 marks

const CCA_RE = /\b(?:CCA|CE|CA|CIA|IA)\b|INTERNAL|CONTINUOUS/;
const ESE_RE = /\bESE\b|END\s*SEM|EXTERNAL/;
const ABSENT_RE = /\b(?:AB|ABSENT)\b/;
const MALPRACTICE_RE = /\b(?:MP|MALPRACTICE)\b/;
const FAIL_RE = /\b(?:FAIL|FAILED)\b/;

const upper = (v) => String(v ?? '').trim().toUpperCase();

const parseMark = (v) => {
  const text = String(v ?? '').trim();
  if (text === '') return NaN;
  const n = Number(text);
  return Number.isFinite(n) && n >= 0 ? n : NaN;
};

const positive = (v) => {
  const n = parseMark(v);
  return n > 0 ? n : 0;
};

/** Fractional pass minimums go up to the next whole number, e.g. 30% of 65 = 19.5 -> 20. */
export const passMinimum = (max, percent) => Math.ceil((max * percent) / 100 - 1e-9);

export const gradeForPercent = (percent, passPercent = DEFAULT_BASE_RULES.PASS_MIN_TOTAL_PERCENT) =>
  GRADE_BANDS.find((b) => percent + 1e-9 >= (b.isPassGrade ? passPercent : b.min)) || GRADE_BANDS[GRADE_BANDS.length - 1];

/**
 * The University export has Assessment Method = CCA/ESE (AM Max = its whole maximum) and
 * Assessment Type = TH/PR (AT Max = the maximum of that part). Sheets with the two swapped also work.
 */
const readComponent = (entry) => {
  const method = upper(entry.assessmentMethod);
  const type = upper(entry.assessmentType);
  const kindOf = (text) => (CCA_RE.test(text) ? 'CCA' : ESE_RE.test(text) ? 'ESE' : '');
  const swapped = !kindOf(method) && Boolean(kindOf(type));
  const kind = (swapped ? kindOf(type) : kindOf(method)) || 'ESE';
  const part = swapped ? method : type;
  const amMax = positive(entry.amMaxMarks);
  const atMax = positive(entry.atMaxMarks);
  const kindMax = swapped ? atMax : amMax;
  const partMax = swapped ? amMax : atMax;

  const marksText = upper(entry.marks);
  const flags = `${marksText} ${upper(entry.remark)}`;
  const mark = parseMark(entry.marks);
  const absent = ABSENT_RE.test(flags);
  const malpractice = MALPRACTICE_RE.test(flags);
  return {
    key: `${kind}|${part}|${upper(entry.teachingLearningMethod)}`,
    kind,
    // A part cannot be worth more than its whole component; some sheets have a wrong part maximum
    max: partMax && kindMax ? Math.min(partMax, kindMax) : partMax || kindMax,
    kindMax: kindMax || partMax,
    mark: Number.isFinite(mark) ? mark : null,
    absent,
    malpractice,
    failRemark: FAIL_RE.test(flags),
    known: Number.isFinite(mark) || absent || malpractice
  };
};

/** Later rows of the same sitting (moderation, re-import) replace earlier ones, unless they are blank. */
const readAttempt = (course) => {
  const parts = new Map();
  for (const entry of Array.isArray(course.entries) ? course.entries : []) {
    const part = readComponent(entry);
    if (part.known || !parts.get(part.key)?.known) parts.set(part.key, part);
  }
  return parts;
};

const evaluateAttempt = (ownParts, borrowable, info, rules) => {
  const parts = new Map(ownParts);
  for (const [key, part] of borrowable) {
    if (!parts.get(key)?.known) parts.set(key, part);
  }
  const list = [...parts.values()];
  const sum = { CCA: { mark: 0, max: 0, kindMax: 0, count: 0, complete: true }, ESE: { mark: 0, max: 0, kindMax: 0, count: 0, complete: true } };
  let aboveMax = false;
  for (const p of list) {
    const s = sum[p.kind];
    const max = p.max || (info.isInternship && list.length === 1 ? Number(rules.INTERNSHIP_MAX_MARKS) || 0 : 0);
    s.count += 1;
    s.kindMax = Math.max(s.kindMax, p.kindMax);
    s.max += max;
    s.mark += p.mark || 0;
    if (!p.known || max === 0) s.complete = false;
    if (max > 0 && p.mark > max) aboveMax = true;
  }
  for (const s of Object.values(sum)) {
    if (s.kindMax > s.max) s.complete = false; // e.g. only the theory part of a theory + practical ESE
  }
  const obtained = sum.CCA.mark + sum.ESE.mark;
  const max = sum.CCA.max + sum.ESE.max;
  const hasMarks = max > 0 && list.some((p) => p.mark !== null);
  const eseMin = passMinimum(sum.ESE.max, rules.PASS_MIN_ESE_PERCENT);
  const totalMin = passMinimum(max, rules.PASS_MIN_TOTAL_PERCENT);
  const result = (status, reason, final = false) => {
    const percent = max > 0 ? (obtained / max) * 100 : 0;
    const band =
      status === 'passed'
        ? gradeForPercent(percent, rules.PASS_MIN_TOTAL_PERCENT)
        : GRADE_BANDS[GRADE_BANDS.length - 1];
    return {
      status,
      reason,
      grade: status === 'pending' ? '' : status === 'absent' ? 'Ab' : band.grade,
      gradePoint: status === 'pending' ? null : status === 'passed' ? band.point : 0,
      obtained,
      max,
      hasMarks,
      isFinal: final,
      eseObtained: sum.ESE.count > 0 ? sum.ESE.mark : null,
      eseMax: sum.ESE.max,
      eseMin,
      totalMin
    };
  };

  const marksText = `ESE ${sum.ESE.mark}/${sum.ESE.max}, needs ${eseMin}`;
  const own = [...ownParts.values()];
  if (list.some((p) => p.malpractice)) return result('failed', 'Malpractice', true);
  const absentPart = list.find((p) => p.absent);
  if (absentPart) return result('absent', `Absent for ${absentPart.kind}`, true);
  if (own.some((p) => p.failRemark)) return result('failed', 'Marked as failed', true);
  if (!hasMarks) return result('pending', 'No marks in the data');
  if (aboveMax) return result('pending', 'Marks are above the maximum; check the sheet');
  // Mark sheets exported before valuation is finished have 0 for every ESE, so 0 is not read as a fail
  if (sum.ESE.count > 0 && sum.ESE.complete && sum.ESE.max > 0 && sum.ESE.mark === 0) {
    return result('pending', 'ESE mark is 0 in the sheet; check that the marks were entered');
  }
  if (sum.ESE.count > 0 && sum.ESE.complete && sum.ESE.mark < eseMin) return result('failed', marksText, true);

  const complete = (sum.CCA.count === 0 || sum.CCA.complete) && (sum.ESE.count === 0 || sum.ESE.complete);
  const coversWholeCourse =
    (sum.CCA.count > 0 && sum.ESE.count > 0) || max >= (Number(info.credits) || 0) * MARKS_PER_CREDIT;
  if (!complete) return result('pending', 'Some marks are missing');
  if (!coversWholeCourse) {
    return result('pending', sum.ESE.count > 0 ? 'CCA marks not in the data' : 'ESE marks not in the data');
  }
  if (obtained < totalMin) return result('failed', `Total ${obtained}/${max}, needs ${totalMin}`, true);
  return result('passed', '', true);
};

const STATUS_RANK = { passed: 3, failed: 2, absent: 1, pending: 0 };

/** `attempts` are all records of the same course code for one student. The best result counts. */
export const evaluateCourseResult = (attempts = [], info = {}, rules = DEFAULT_BASE_RULES) => {
  const readable = attempts.map(readAttempt).filter((parts) => parts.size > 0);
  // A course selection row has no marks; it is not an attempt once the mark sheet is uploaded
  const withMarks = readable.filter((parts) => [...parts.values()].some((part) => part.known));
  const parsed = withMarks.length > 0 ? withMarks : readable;
  if (parsed.length === 0) return { ...evaluateAttempt(new Map(), new Map(), info, rules), attempts: attempts.length };

  let best = null;
  for (const parts of parsed) {
    const borrowable = new Map();
    for (const other of parsed) {
      if (other === parts) continue;
      for (const [key, part] of other) {
        if (part.known && (!borrowable.has(key) || (part.mark ?? -1) > (borrowable.get(key).mark ?? -1))) borrowable.set(key, part);
      }
    }
    const res = evaluateAttempt(parts, borrowable, info, rules);
    const gain = best ? STATUS_RANK[res.status] - STATUS_RANK[best.status] : 1;
    if (gain > 0 || (gain === 0 && res.max > 0 && res.obtained / res.max > (best.max > 0 ? best.obtained / best.max : 0))) best = res;
  }
  return { ...best, attempts: parsed.length };
};

/** Clause 22.4: grade points weighted by course credits. Pending courses are left out. */
export const creditWeightedAverage = (items = [], rules = DEFAULT_BASE_RULES) => {
  let points = 0;
  let credits = 0;
  for (const { result, credits: cr } of items) {
    if (result.gradePoint === null) continue;
    points += cr * result.gradePoint;
    credits += cr;
  }
  if (credits === 0) return null;
  const scale = Number(rules.CGPA_SCALE) > 0 ? Number(rules.CGPA_SCALE) / 10 : 1;
  const decimals = Number.isFinite(Number(rules.CGPA_DECIMALS)) ? Number(rules.CGPA_DECIMALS) : 3;
  return Number(((points / credits) * scale).toFixed(decimals));
};

export const courseResultKey = (course = {}) =>
  String(course.courseCode || '').trim().toUpperCase().replace(/\s+/g, '').replace(/[#:,;]+$/g, '') || course.courseName || '';

export const lookupCourseResult = (audit, course) => audit?.courseResults?.[courseResultKey(course)] || null;

export const isNotPassed = (audit, course) => {
  const status = lookupCourseResult(audit, course)?.status;
  return status === 'failed' || status === 'absent';
};

export const formatCourseResult = (result) => {
  const repeated = result.attempts > 1 ? ` · best of ${result.attempts}` : '';
  if (result.status === 'passed') return `Passed, ${result.grade} (${result.gradePoint})${repeated}`;
  if (result.status === 'pending') return `Not complete: ${result.reason}`;
  return `${result.status === 'absent' ? 'Absent' : 'Not passed'}: ${result.reason}${repeated}`;
};

export const formatScore = (audit) =>
  `${audit.cumulativePercent}% / CGPA ${audit.estimatedCgpa === null ? 'pending' : `${audit.estimatedCgpa}${audit.cgpaProvisional ? ' so far' : ''}`}`;
