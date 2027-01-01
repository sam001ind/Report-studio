/**
 * Configurable Multi-University Academic Stream & Audit Rules Store
 * (FYUGP / FYIMP / SLL / Custom Streams & University Profiles)
 *
 * Stores ONLY non-PII rule configuration in localStorage (mirrored in memory for fast reads
 * across 1M+ student course rows) and broadcasts a live event whenever rules are updated.
 */

export const FYUGP_RULES_STORAGE_KEY = 'opsgrid_fyugp_rules_config_v1';
export const FYUGP_PROFILES_STORAGE_KEY = 'opsgrid_fyugp_rules_profiles_v2';
export const FYUGP_RULES_UPDATED_EVENT = 'opsgrid:fyugp-rules-updated';

export const DEFAULT_PROFILE_ID = 'kannur_fyugp_2024';

export const STREAM_COLOR_PALETTES = {
  sky: {
    label: 'Sky Blue',
    bg: 'rgba(2, 132, 199, 0.14)',
    border: 'rgba(2, 132, 199, 0.34)',
    color: '#0369a1'
  },
  violet: {
    label: 'Violet',
    bg: 'rgba(124, 58, 237, 0.14)',
    border: 'rgba(124, 58, 237, 0.34)',
    color: '#6d28d9'
  },
  rose: {
    label: 'Rose',
    bg: 'rgba(225, 29, 72, 0.13)',
    border: 'rgba(225, 29, 72, 0.34)',
    color: '#be123c'
  },
  emerald: {
    label: 'Emerald',
    bg: 'rgba(5, 150, 105, 0.13)',
    border: 'rgba(5, 150, 105, 0.36)',
    color: '#047857'
  },
  amber: {
    label: 'Amber',
    bg: 'rgba(217, 119, 6, 0.14)',
    border: 'rgba(217, 119, 6, 0.36)',
    color: '#b45309'
  },
  slate: {
    label: 'Slate',
    bg: 'rgba(100, 116, 139, 0.13)',
    border: 'rgba(100, 116, 139, 0.3)',
    color: '#475569'
  }
};

export const PATHWAY_KEYS = [
  'singleMajor',
  'majorWithMinor',
  'majorWithVocationalMinor',
  'majorWithMultipleDisciplines',
  'doubleMajor',
  'multidisciplinary'
];

export const DEFAULT_PATHWAY_CONFIG = {
  singleMajor: { enabled: true, label: 'Single Major' },
  majorWithMinor: { enabled: true, label: 'Major with Minor' },
  majorWithVocationalMinor: { enabled: true, label: 'Major with Vocational Minor' },
  majorWithMultipleDisciplines: { enabled: true, label: 'Major with Multiple Disciplines' },
  doubleMajor: { enabled: true, label: 'Double Major' },
  multidisciplinary: { enabled: true, label: 'Multidisciplinary / Interdisciplinary' }
};

export const DEFAULT_COURSE_CLASSIFICATION = {
  universityPrefixes: ['KU', 'NG'],
  allowAnyTwoLetterPrefix: true,
  foundationCategories: [
    { code: 'AEC', label: 'Ability Enhancement Course', minCredits: 12, courseCredits: null, aliases: [] },
    { code: 'MDC', label: 'Multidisciplinary Course', minCredits: 9, courseCredits: null, aliases: [] },
    { code: 'VAC', label: 'Value Added Course', minCredits: 9, courseCredits: null, aliases: [] },
    { code: 'SEC', label: 'Skill Enhancement Course', minCredits: 9, courseCredits: null, aliases: [] }
  ],
  disciplineCategories: ['DSC', 'DSE', 'CAP', 'PRO', 'RES', 'PRJ', 'DIS'],
  majorPoolCategories: ['DSC', 'DSE'],
  projectCategories: ['PRO', 'PRJ', 'RES', 'CAP', 'DIS'],
  vocationalMinorKeywords: ['VOC', 'BVOC', 'VOCATIONAL'],
  vocationalSubjectCodes: [],
  level300Min: 300,
  internship: {
    codeKeywords: ['INTERN', 'INT', 'OJT'],
    titleKeywords: ['INTERNSHIP', 'ON THE JOB TRAINING'],
    dueBySemester: 5
  }
};

export const DEFAULT_KANNUR_STREAM_OVERRIDES = {
  SLL: {
    ENABLE_4YR_EXIT: false,
    ENABLE_HONOURS_ENTRY: false,
    ENABLE_RESEARCH_ENTRY: false,
    INTERNSHIP_DUE_BY_SEMESTER: 0
  },
  // FYIMP regulation (July 2026): 7.2 (8 years) and 10.1 (33 foundation credits: AEC 9, MDC 9, VAC 6, SEC 9)
  FYIMP: {
    INTERNSHIP_DUE_BY_SEMESTER: 6,
    MAX_YEARS_DURATION: 8,
    MAX_YEARS_3YR: 8,
    FOUNDATION_TOTAL_CREDITS: 33,
    FOUNDATION_BREAKDOWN: { AEC: 9, VAC: 6 },
    SLOW_PACE_4YR_MAX_SEMESTERS: 12
  }
};

// Programmes whose major papers change subject code part-way in the published syllabus. BA Social Science -
// History uses HIS in Semesters 1-2 and SSH from Semester 3; AI & Machine Learning follows Computer Science.
// BBA Hospital Administration papers are coded BHA, which is also the code of Bharatanatyam.
// `always`: having papers under both codes is enough. Otherwise the student must be in the `to` programme.
export const SUBJECT_CODE_CHANGES = [
  { from: 'HIS', to: 'SSH', always: true },
  { from: 'CSC', to: 'AIM', always: false },
  { from: 'BHA', to: 'BBH', always: false }
];

// Programmes admitted as a Double Major: [Major A, Major B]
export const DOUBLE_MAJOR_PROGRAMMES = [
  ['ARS', 'ISH'],
  ['URD', 'ISH']
];

// Clause 22.2. The lowest passing grade starts at the active pass percentage.
export const GRADE_BANDS = [
  { min: 95, grade: 'O', point: 10 },
  { min: 85, grade: 'A+', point: 9 },
  { min: 75, grade: 'A', point: 8 },
  { min: 65, grade: 'B+', point: 7 },
  { min: 55, grade: 'B', point: 6 },
  { min: 45, grade: 'C', point: 5 },
  { min: 35, grade: 'P', point: 4, isPassGrade: true },
  { min: 0, grade: 'F', point: 0 }
];

export const DEFAULT_BASE_RULES = {
  EXIT_3YR_MIN_CREDITS: 133,
  EXIT_3YR_MAX_CREDITS: 180,
  EXIT_4YR_MIN_CREDITS: 177,
  EXIT_4YR_SEM78_CREDITS: 44,
  EXIT_4YR_MAX_CREDITS: 240,
  ENABLE_3YR_EXIT: true,
  ENABLE_4YR_EXIT: true,
  ENABLE_HONOURS_ENTRY: true,
  ENABLE_RESEARCH_ENTRY: true,
  MAX_YEARS_DURATION: 8,
  MAX_YEARS_3YR: 6, // Clause 7.2
  STANDARD_3YR_SEMESTERS: 6,
  STANDARD_4YR_SEMESTERS: 8,
  CGPA_SCALE: 10,
  CGPA_DECIMALS: 3,
  PASS_MIN_ESE_PERCENT: 30,
  PASS_MIN_TOTAL_PERCENT: 35,
  FAST_TRACK_3YR_SEMESTERS: 5,
  FAST_TRACK_4YR_SEMESTERS: 7,
  FAST_TRACK_SEMESTERS: 7,
  // Clause 7.4
  SLOW_PACE_3YR_MAX_SEMESTERS: 10,
  SLOW_PACE_4YR_MAX_SEMESTERS: 12,
  ALLOW_SLOW_PACE_BELOW_MIN: true,
  MIN_SEMESTER_CREDITS: 16,
  MAX_SEMESTER_CREDITS: 30,
  CCA_THEORY_PERCENT: 30,
  ESE_THEORY_PERCENT: 70,
  CCA_PRACTICAL_PERCENT: 40,
  ESE_PRACTICAL_PERCENT: 60,
  CCA_IMPROVEMENT_ALLOWED: false,
  FOUNDATION_COURSE_CREDITS: 3,
  DISCIPLINE_COURSE_CREDITS: 4,
  FOUNDATION_TOTAL_CREDITS: 39,
  FOUNDATION_BREAKDOWN: {
    AEC: 12,
    MDC: 9,
    VAC: 9,
    SEC: 9
  },
  INTERNSHIP_CREDITS: 2,
  INTERNSHIP_MAX_MARKS: 50,
  INTERNSHIP_REQUIRED: true,
  INTERNSHIP_DUE_BY_SEMESTER: 5,
  INTERNSHIP_DEADLINE_STRICT: false,
  KKS_REQUIRED: true,
  disabledMandatoryRuleIds: [],
  disabledPathwayKeys: [],
  DISCIPLINE_3YR_MIN_CREDITS: 92,
  MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP: 94,
  MAJOR_MIN_CREDITS: 68,
  MAJOR_4YR_MIN_CREDITS: 88,
  MAJOR_LEVEL_300_PLUS_MIN_COURSES: 10,
  SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS: 24,
  MINOR_MIN_CREDITS: 24,
  MINOR_4YR_MIN_CREDITS: 32,
  VOCATIONAL_MINOR_MIN_CREDITS: 24,
  VOCATIONAL_MINOR_4YR_MIN_CREDITS: 32,
  HONOURS_PROJECT_MIN_CREDITS: 12,
  REQUIRE_HONOURS_PROJECT_FOR_4YR: false,
  MULTI_DISC_EACH_MINOR_CREDITS: 12,
  DOUBLE_MAJOR_B_MIN_CREDITS: 54,
  // Clause 14.4 says 54, but the University's own course table (section 15) adds up to 53
  DOUBLE_MAJOR_B_TABLE_CREDITS: 53,
  DOUBLE_MAJOR_B_HONOURS_BRIDGE_CREDITS: 14,
  IN_PROGRESS_DOUBLE_MAJOR_MIN_B: 36,
  IN_PROGRESS_DOUBLE_MAJOR_RATIO_MIN_B: 28,
  IN_PROGRESS_DOUBLE_MAJOR_RATIO: 0.7,
  IN_PROGRESS_MULTI_DISC_MIN_EACH_MINOR: 12,
  IN_PROGRESS_MINOR_MIN_B: 12,
  MULTIDISC_TOP_SUBJECT_MAX_PERCENT: 60,
  RESEARCH_MIN_PERCENT: 75,
  RESEARCH_MIN_CGPA: 7.5,
  HONOURS_RULE_LABEL: 'Clause 10.3.1',
  DOUBLE_MAJOR_RULE_LABEL: 'Clause 14.4',
  RESEARCH_SCORE_RULE_LABEL: 'Clause 3.10',
  RESEARCH_DEPT_NOTE:
    'Clause 3.9: Offering department must be a recognized research department or have ≥ 2 PhD faculty (subject to seat capacity).',
  RESEARCH_MENTOR_NOTE:
    'Clause 3.11: Student must be mentored by a faculty member holding a PhD.'
};

export const DEFAULT_STREAMS = [
  {
    id: 'SLL',
    label: 'SLL (Lifelong Learning / Private)',
    keywords: ['SLL', 'SCHOOL OF LIFELONG', 'LIFELONG LEARNING', 'PRIVATE', 'PRIVATE REGISTRATION'],
    color: 'rose',
    enabled: true
  },
  {
    id: 'FYIMP',
    label: 'FYIMP (5-Year Integrated)',
    keywords: ['FYIMP', 'FIVE YEAR INTEGRATED'],
    color: 'violet',
    enabled: true
  },
  {
    id: 'FYUGP',
    label: 'FYUGP (4-Year UG)',
    keywords: ['FYUGP', 'FOUR YEAR UNDERGRADUATE', 'FOUR YEAR UNDER GRADUATE'],
    color: 'sky',
    enabled: true
  }
];

export const DEFAULT_KKS_CONFIG = {
  semesterNumber: 3,
  languageSubjectCodes: [
    'MAL', 'ENG', 'FNG', 'HIN', 'FHI', 'ARB', 'AFU', 'AFZ',
    'KAN', 'SAN', 'URD', 'TAM', 'FRE', 'GER', 'RUS', 'SYR'
  ],
  explicitCourseCodes: [
    'KU3MDCMAL103',
    'KU3MDCMAL104',
    'NG3MDCENG201',
    'KU3MDCGEL201'
  ],
  titleKeywords: [
    'KERALA',
    'KERALIYA',
    'കേരള',
    'KKS',
    '(KS)',
    'MDC 3 (KS)'
  ]
};

export const DEFAULT_MANDATORY_COURSES = [
  {
    id: 'kks_mdc',
    name: 'Kerala Knowledge System (KKS)',
    enabled: true,
    appliesToExit: 'exit3Yr',
    allowedCategories: ['MDC'],
    minCourses: 1,
    targetSemester: DEFAULT_KKS_CONFIG.semesterNumber,
    subjectCodes: [...DEFAULT_KKS_CONFIG.languageSubjectCodes],
    explicitCourseCodes: [...DEFAULT_KKS_CONFIG.explicitCourseCodes],
    explicitCourseCodeMeta: [
      { code: 'KU3MDCMAL103', sourceType: 'verified', note: 'Malayalam syllabus KKS MDC 3' },
      { code: 'KU3MDCMAL104', sourceType: 'verified', note: 'Modified Malayalam syllabus (Dec 2026)' },
      { code: 'NG3MDCENG201', sourceType: 'verified', note: 'Autonomous/affiliated English KKS MDC' },
      { code: 'KU3MDCGEL201', sourceType: 'exception', note: 'BoS/UO Non-Language Kerala-specific MDC' }
    ],
    titleKeywords: [...DEFAULT_KKS_CONFIG.titleKeywords],
    clauseLabel: 'Cl. 3.21 / 14.8.1'
  }
];

export const DEFAULT_COURSE_RESTRICTION_RULES = [
  {
    id: 'eng_no_fng',
    name: 'English ↔ Functional English (Mutual Restriction)',
    enabled: true,
    mode: 'pair', // 'pair' | 'mutual_group'
    programmeSubjectCodes: ['ENG'],
    programmeNameKeywords: ['IN ENGLISH', '-ENGLISH-', 'BA ENGLISH', 'ENGLISH STUDIES'],
    excludeProgrammeKeywords: ['FUNCTIONAL ENGLISH'],
    restrictedCourseSubjectCodes: ['FNG', 'FEN'],
    restrictedProgrammeNameKeywords: ['FUNCTIONAL ENGLISH'],
    restrictedExcludeProgrammeKeywords: [],
    groupMembers: [], // used when mode === 'mutual_group', e.g. ['ENG', 'FNG/FEN', 'HIN']
    restrictedCourseCategories: [], // [] = all non-excluded categories
    excludeCourseCategories: ['AEC'], // exclude general language AEC foundation by default
    applyToStreams: [], // [] = all streams
    applyToSemesters: [], // [] = all semesters
    blocksExit: false,
    bidirectional: true,
    clauseLabel: 'University Programme Paper Restriction',
    note: 'Students of English cannot study Functional English papers and vice versa (excluding general AEC), unless granted University permission.'
  }
];

const cloneCourseRestrictionRules = (list = DEFAULT_COURSE_RESTRICTION_RULES) =>
  (Array.isArray(list) ? list : []).map((rule) => ({
    id: String(rule.id || ''),
    name: String(rule.name || ''),
    enabled: rule.enabled !== false,
    mode: rule.mode === 'mutual_group' ? 'mutual_group' : 'pair',
    programmeSubjectCodes: Array.isArray(rule.programmeSubjectCodes) ? [...rule.programmeSubjectCodes] : [],
    programmeNameKeywords: Array.isArray(rule.programmeNameKeywords) ? [...rule.programmeNameKeywords] : [],
    excludeProgrammeKeywords: Array.isArray(rule.excludeProgrammeKeywords) ? [...rule.excludeProgrammeKeywords] : [],
    restrictedCourseSubjectCodes: Array.isArray(rule.restrictedCourseSubjectCodes) ? [...rule.restrictedCourseSubjectCodes] : [],
    restrictedProgrammeNameKeywords: Array.isArray(rule.restrictedProgrammeNameKeywords) ? [...rule.restrictedProgrammeNameKeywords] : [],
    restrictedExcludeProgrammeKeywords: Array.isArray(rule.restrictedExcludeProgrammeKeywords) ? [...rule.restrictedExcludeProgrammeKeywords] : [],
    groupMembers: Array.isArray(rule.groupMembers) ? [...rule.groupMembers] : [],
    restrictedCourseCategories: Array.isArray(rule.restrictedCourseCategories) ? [...rule.restrictedCourseCategories] : [],
    excludeCourseCategories: Array.isArray(rule.excludeCourseCategories) ? [...rule.excludeCourseCategories] : [],
    applyToStreams: Array.isArray(rule.applyToStreams) ? [...rule.applyToStreams] : [],
    applyToSemesters: Array.isArray(rule.applyToSemesters) ? [...rule.applyToSemesters] : [],
    blocksExit: Boolean(rule.blocksExit),
    bidirectional: rule.bidirectional !== false,
    clauseLabel: String(rule.clauseLabel || ''),
    note: String(rule.note || '')
  }));

const cloneCourseClassification = (cc = DEFAULT_COURSE_CLASSIFICATION) => ({
  universityPrefixes: Array.isArray(cc?.universityPrefixes) ? [...cc.universityPrefixes] : ['KU', 'NG'],
  allowAnyTwoLetterPrefix: cc?.allowAnyTwoLetterPrefix !== false,
  foundationCategories: Array.isArray(cc?.foundationCategories)
    ? cc.foundationCategories.map((c) => ({
        code: c.code,
        label: c.label,
        minCredits: c.minCredits,
        courseCredits: c.courseCredits ?? null,
        aliases: Array.isArray(c.aliases) ? [...c.aliases] : []
      }))
    : DEFAULT_COURSE_CLASSIFICATION.foundationCategories.map((c) => ({ ...c, aliases: [...c.aliases] })),
  disciplineCategories: Array.isArray(cc?.disciplineCategories)
    ? [...cc.disciplineCategories]
    : [...DEFAULT_COURSE_CLASSIFICATION.disciplineCategories],
  majorPoolCategories: Array.isArray(cc?.majorPoolCategories)
    ? [...cc.majorPoolCategories]
    : [...DEFAULT_COURSE_CLASSIFICATION.majorPoolCategories],
  projectCategories: Array.isArray(cc?.projectCategories)
    ? [...cc.projectCategories]
    : [...DEFAULT_COURSE_CLASSIFICATION.projectCategories],
  vocationalMinorKeywords: Array.isArray(cc?.vocationalMinorKeywords)
    ? [...cc.vocationalMinorKeywords]
    : [...DEFAULT_COURSE_CLASSIFICATION.vocationalMinorKeywords],
  vocationalSubjectCodes: Array.isArray(cc?.vocationalSubjectCodes)
    ? [...cc.vocationalSubjectCodes]
    : [],
  level300Min: Number.isFinite(Number(cc?.level300Min)) ? Number(cc.level300Min) : 300,
  internship: {
    codeKeywords: Array.isArray(cc?.internship?.codeKeywords)
      ? [...cc.internship.codeKeywords]
      : [...DEFAULT_COURSE_CLASSIFICATION.internship.codeKeywords],
    titleKeywords: Array.isArray(cc?.internship?.titleKeywords)
      ? [...cc.internship.titleKeywords]
      : [...DEFAULT_COURSE_CLASSIFICATION.internship.titleKeywords],
    dueBySemester: Number.isFinite(Number(cc?.internship?.dueBySemester))
      ? Number(cc.internship.dueBySemester)
      : DEFAULT_COURSE_CLASSIFICATION.internship.dueBySemester
  }
});

const cloneMandatoryCourses = (list = DEFAULT_MANDATORY_COURSES) =>
  (Array.isArray(list) ? list : []).map((rule) => ({
    id: rule.id,
    name: rule.name,
    enabled: rule.enabled !== false,
    appliesToExit: rule.appliesToExit || 'exit3Yr',
    allowedCategories: Array.isArray(rule.allowedCategories) ? [...rule.allowedCategories] : [],
    minCourses: Number.isFinite(Number(rule.minCourses)) ? Number(rule.minCourses) : 1,
    targetSemester: Number.isFinite(Number(rule.targetSemester)) ? Number(rule.targetSemester) : 0,
    subjectCodes: Array.isArray(rule.subjectCodes) ? [...rule.subjectCodes] : [],
    explicitCourseCodes: Array.isArray(rule.explicitCourseCodes) ? [...rule.explicitCourseCodes] : [],
    explicitCourseCodeMeta: Array.isArray(rule.explicitCourseCodeMeta)
      ? rule.explicitCourseCodeMeta.map((m) => ({ ...m }))
      : [],
    titleKeywords: Array.isArray(rule.titleKeywords) ? [...rule.titleKeywords] : [],
    clauseLabel: String(rule.clauseLabel || '')
  }));

const clonePathwayConfig = (pc = DEFAULT_PATHWAY_CONFIG) => {
  const out = {};
  for (const key of PATHWAY_KEYS) {
    out[key] = {
      enabled: pc?.[key]?.enabled !== false,
      label: String(pc?.[key]?.label || DEFAULT_PATHWAY_CONFIG[key].label)
    };
  }
  return out;
};

export const cloneBaseRules = (rules = DEFAULT_BASE_RULES) => ({
  ...DEFAULT_BASE_RULES,
  ...(rules || {}),
  FOUNDATION_BREAKDOWN: {
    ...(rules?.FOUNDATION_BREAKDOWN ? {} : DEFAULT_BASE_RULES.FOUNDATION_BREAKDOWN),
    ...(rules?.FOUNDATION_BREAKDOWN || {})
  },
  disabledMandatoryRuleIds: Array.isArray(rules?.disabledMandatoryRuleIds)
    ? [...rules.disabledMandatoryRuleIds]
    : [],
  disabledPathwayKeys: Array.isArray(rules?.disabledPathwayKeys)
    ? [...rules.disabledPathwayKeys]
    : []
});

// Rules saved on a computer before a default was corrected still hold the old value. Revision 2 corrected the
// slow-pace limits and the FYIMP foundation credits; values the user had changed are left alone.
const RULES_REVISION = 2;

const correctOldDefaults = (raw) => {
  const isKannur = !raw.id || raw.id === DEFAULT_PROFILE_ID || /kannur/i.test(raw.universityName || '');
  if (!isKannur || Number(raw.rulesRevision) >= RULES_REVISION) return raw;
  const baseRules = { ...(raw.baseRules || {}) };
  if (baseRules.SLOW_PACE_3YR_MAX_SEMESTERS === 8) delete baseRules.SLOW_PACE_3YR_MAX_SEMESTERS;
  if (baseRules.SLOW_PACE_4YR_MAX_SEMESTERS === 10) delete baseRules.SLOW_PACE_4YR_MAX_SEMESTERS;
  const fyimp = raw.streamOverrides?.FYIMP;
  const addFyimp =
    fyimp && fyimp.FOUNDATION_TOTAL_CREDITS === undefined && fyimp.FOUNDATION_BREAKDOWN === undefined &&
    (baseRules.FOUNDATION_TOTAL_CREDITS ?? 39) === 39;
  return {
    ...raw,
    baseRules,
    streamOverrides: addFyimp
      ? { ...raw.streamOverrides, FYIMP: { ...DEFAULT_KANNUR_STREAM_OVERRIDES.FYIMP, ...fyimp } }
      : raw.streamOverrides
  };
};

export const DEFAULT_FYUGP_RULES_CONFIG = {
  version: 2,
  rulesRevision: RULES_REVISION,
  id: DEFAULT_PROFILE_ID,
  universityName: 'Kannur University',
  schemeName: 'FYUGP 2024 Regulations',
  streams: DEFAULT_STREAMS.map((s) => ({ ...s, keywords: [...s.keywords] })),
  courseClassification: cloneCourseClassification(DEFAULT_COURSE_CLASSIFICATION),
  mandatoryCourses: cloneMandatoryCourses(DEFAULT_MANDATORY_COURSES),
  courseRestrictionRules: cloneCourseRestrictionRules(DEFAULT_COURSE_RESTRICTION_RULES),
  // Counts differ by university and semester, so none are assumed until entered in the editor
  semesterPaperRules: { enabled: true, blocksExit: false, base: {}, streams: {}, exceptions: [] },
  pathwayConfig: clonePathwayConfig(DEFAULT_PATHWAY_CONFIG),
  customPathways: [],
  baseRules: cloneBaseRules(DEFAULT_BASE_RULES),
  streamOverrides: {
    SLL: { ...DEFAULT_KANNUR_STREAM_OVERRIDES.SLL },
    FYIMP: { ...DEFAULT_KANNUR_STREAM_OVERRIDES.FYIMP }
  },
  kks: {
    semesterNumber: DEFAULT_KKS_CONFIG.semesterNumber,
    languageSubjectCodes: [...DEFAULT_KKS_CONFIG.languageSubjectCodes],
    explicitCourseCodes: [...DEFAULT_KKS_CONFIG.explicitCourseCodes],
    titleKeywords: [...DEFAULT_KKS_CONFIG.titleKeywords]
  }
};

const NUMERIC_RULE_LIMITS = {
  EXIT_3YR_MIN_CREDITS: [0, 500],
  EXIT_3YR_MAX_CREDITS: [0, 600],
  EXIT_4YR_MIN_CREDITS: [0, 600],
  EXIT_4YR_SEM78_CREDITS: [0, 300],
  EXIT_4YR_MAX_CREDITS: [0, 800],
  MAX_YEARS_DURATION: [1, 20],
  MAX_YEARS_3YR: [1, 20],
  STANDARD_3YR_SEMESTERS: [2, 12],
  STANDARD_4YR_SEMESTERS: [4, 16],
  CGPA_SCALE: [4, 10],
  CGPA_DECIMALS: [0, 4],
  PASS_MIN_ESE_PERCENT: [0, 100],
  PASS_MIN_TOTAL_PERCENT: [0, 100],
  FAST_TRACK_3YR_SEMESTERS: [1, 12],
  FAST_TRACK_4YR_SEMESTERS: [1, 16],
  FAST_TRACK_SEMESTERS: [1, 16],
  SLOW_PACE_3YR_MAX_SEMESTERS: [6, 16],
  SLOW_PACE_4YR_MAX_SEMESTERS: [8, 18],
  MIN_SEMESTER_CREDITS: [0, 40],
  MAX_SEMESTER_CREDITS: [0, 60],
  CCA_THEORY_PERCENT: [0, 100],
  ESE_THEORY_PERCENT: [0, 100],
  CCA_PRACTICAL_PERCENT: [0, 100],
  ESE_PRACTICAL_PERCENT: [0, 100],
  FOUNDATION_COURSE_CREDITS: [0.5, 20],
  DISCIPLINE_COURSE_CREDITS: [0.5, 20],
  FOUNDATION_TOTAL_CREDITS: [0, 300],
  INTERNSHIP_CREDITS: [0, 40],
  INTERNSHIP_MAX_MARKS: [1, 500],
  INTERNSHIP_DUE_BY_SEMESTER: [0, 10],
  DISCIPLINE_3YR_MIN_CREDITS: [0, 400],
  MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP: [0, 400],
  MAJOR_MIN_CREDITS: [0, 400],
  MAJOR_4YR_MIN_CREDITS: [0, 400],
  MAJOR_LEVEL_300_PLUS_MIN_COURSES: [0, 50],
  SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS: [0, 200],
  MINOR_MIN_CREDITS: [0, 200],
  MINOR_4YR_MIN_CREDITS: [0, 200],
  VOCATIONAL_MINOR_MIN_CREDITS: [0, 200],
  VOCATIONAL_MINOR_4YR_MIN_CREDITS: [0, 200],
  HONOURS_PROJECT_MIN_CREDITS: [0, 60],
  MULTI_DISC_EACH_MINOR_CREDITS: [0, 200],
  DOUBLE_MAJOR_B_MIN_CREDITS: [0, 300],
  DOUBLE_MAJOR_B_TABLE_CREDITS: [0, 300],
  DOUBLE_MAJOR_B_HONOURS_BRIDGE_CREDITS: [0, 100],
  IN_PROGRESS_DOUBLE_MAJOR_MIN_B: [0, 200],
  IN_PROGRESS_DOUBLE_MAJOR_RATIO_MIN_B: [0, 200],
  IN_PROGRESS_DOUBLE_MAJOR_RATIO: [0, 1],
  IN_PROGRESS_MULTI_DISC_MIN_EACH_MINOR: [0, 200],
  IN_PROGRESS_MINOR_MIN_B: [0, 200],
  MULTIDISC_TOP_SUBJECT_MAX_PERCENT: [0, 100],
  RESEARCH_MIN_PERCENT: [0, 100],
  RESEARCH_MIN_CGPA: [0, 10]
};

const BOOLEAN_RULE_KEYS = [
  'INTERNSHIP_REQUIRED',
  'INTERNSHIP_DEADLINE_STRICT',
  'ALLOW_SLOW_PACE_BELOW_MIN',
  'CCA_IMPROVEMENT_ALLOWED',
  'REQUIRE_HONOURS_PROJECT_FOR_4YR',
  'KKS_REQUIRED',
  'ENABLE_3YR_EXIT',
  'ENABLE_4YR_EXIT',
  'ENABLE_HONOURS_ENTRY',
  'ENABLE_RESEARCH_ENTRY'
];

const TEXT_RULE_KEYS = [
  'HONOURS_RULE_LABEL',
  'DOUBLE_MAJOR_RULE_LABEL',
  'RESEARCH_SCORE_RULE_LABEL',
  'RESEARCH_DEPT_NOTE',
  'RESEARCH_MENTOR_NOTE'
];

const sanitizeSlugId = (val = '', fallback = 'custom_profile') => {
  const cleaned = String(val || '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 48);
  return cleaned || fallback;
};

const sanitizeStreamId = (val = '') =>
  String(val || '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9_-]/g, '')
    .slice(0, 20);

const sanitizeCategoryCode = (val = '') =>
  String(val || '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, '')
    .slice(0, 12);

const sanitizeKeywordList = (list, { upper = false } = {}) => {
  const arr = Array.isArray(list)
    ? list
    : typeof list === 'string'
      ? list.split(/[\n,;]+/)
      : [];
  const seen = new Set();
  const out = [];
  for (let i = 0; i < arr.length; i++) {
    const raw = String(arr[i] || '').trim();
    if (!raw) continue;
    const cleaned = upper ? raw.toUpperCase() : raw;
    const key = cleaned.toUpperCase();
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(cleaned);
  }
  return out;
};

const sanitizeCourseClassification = (rawCc) => {
  if (!rawCc || typeof rawCc !== 'object' || Array.isArray(rawCc)) {
    return cloneCourseClassification(DEFAULT_COURSE_CLASSIFICATION);
  }

  const rawPrefixes =
    Array.isArray(rawCc.universityPrefixes) || typeof rawCc.universityPrefixes === 'string'
      ? sanitizeKeywordList(rawCc.universityPrefixes, { upper: true })
          .map((p) => p.replace(/[^A-Z0-9]/g, '').slice(0, 8))
          .filter(Boolean)
      : [...DEFAULT_COURSE_CLASSIFICATION.universityPrefixes];

  // Foundation categories: allow 0..N categories (if field explicitly provided as array)
  let foundationCategories;
  if (Array.isArray(rawCc.foundationCategories)) {
    const seenCodes = new Set();
    foundationCategories = [];
    for (let i = 0; i < rawCc.foundationCategories.length; i++) {
      const item = rawCc.foundationCategories[i];
      if (!item || typeof item !== 'object') continue;
      const code = sanitizeCategoryCode(item.code);
      if (!code || code.length < 2 || seenCodes.has(code)) continue;
      seenCodes.add(code);
      const minCrNum = Number(item.minCredits);
      const minCredits = Number.isFinite(minCrNum) ? Math.min(200, Math.max(0, minCrNum)) : 0;
      const rawCourseCr = item.courseCredits;
      const courseCrNum = rawCourseCr === null || rawCourseCr === undefined || rawCourseCr === '' ? NaN : Number(rawCourseCr);
      const courseCredits =
        Number.isFinite(courseCrNum) && courseCrNum > 0
          ? Math.min(20, Math.max(0.5, courseCrNum))
          : null;
      const aliases = sanitizeKeywordList(item.aliases, { upper: true })
        .map((a) => sanitizeCategoryCode(a))
        .filter((a) => a && a.length >= 2 && a !== code);
      foundationCategories.push({
        code,
        label: String(item.label || code).trim().slice(0, 60) || code,
        minCredits,
        courseCredits,
        aliases
      });
    }
  } else {
    foundationCategories = DEFAULT_COURSE_CLASSIFICATION.foundationCategories.map((c) => ({
      ...c,
      aliases: [...c.aliases]
    }));
  }

  // Discipline categories: ensure at least 1
  const rawDisc =
    Array.isArray(rawCc.disciplineCategories) || typeof rawCc.disciplineCategories === 'string'
      ? sanitizeKeywordList(rawCc.disciplineCategories, { upper: true })
          .map((c) => sanitizeCategoryCode(c))
          .filter((c) => c && c.length >= 2)
      : [...DEFAULT_COURSE_CLASSIFICATION.disciplineCategories];
  const disciplineCategories = rawDisc.length > 0 ? rawDisc : ['DSC'];

  const rawMajorPool =
    Array.isArray(rawCc.majorPoolCategories) || typeof rawCc.majorPoolCategories === 'string'
      ? sanitizeKeywordList(rawCc.majorPoolCategories, { upper: true })
          .map((c) => sanitizeCategoryCode(c))
          .filter((c) => c && disciplineCategories.includes(c))
      : DEFAULT_COURSE_CLASSIFICATION.majorPoolCategories.filter((c) => disciplineCategories.includes(c));
  const majorPoolCategories = rawMajorPool.length > 0 ? rawMajorPool : [...disciplineCategories];

  const rawProj =
    Array.isArray(rawCc.projectCategories) || typeof rawCc.projectCategories === 'string'
      ? sanitizeKeywordList(rawCc.projectCategories, { upper: true })
          .map((c) => sanitizeCategoryCode(c))
          .filter((c) => c && c.length >= 2)
      : [...DEFAULT_COURSE_CLASSIFICATION.projectCategories];
  const projectCategories = rawProj;

  const vocationalMinorKeywords =
    Array.isArray(rawCc.vocationalMinorKeywords) || typeof rawCc.vocationalMinorKeywords === 'string'
      ? sanitizeKeywordList(rawCc.vocationalMinorKeywords, { upper: true })
      : [...DEFAULT_COURSE_CLASSIFICATION.vocationalMinorKeywords];

  const vocationalSubjectCodes =
    Array.isArray(rawCc.vocationalSubjectCodes) || typeof rawCc.vocationalSubjectCodes === 'string'
      ? sanitizeKeywordList(rawCc.vocationalSubjectCodes, { upper: true })
          .map((c) => c.replace(/[^A-Z0-9]/g, ''))
          .filter(Boolean)
      : [];

  const lvlNum = Number(rawCc.level300Min);
  const level300Min = Number.isFinite(lvlNum) && lvlNum >= 0 && lvlNum <= 900 ? Math.round(lvlNum) : 300;

  const rawInt = rawCc.internship && typeof rawCc.internship === 'object' ? rawCc.internship : {};
  const intCodeKws =
    Array.isArray(rawInt.codeKeywords) || typeof rawInt.codeKeywords === 'string'
      ? sanitizeKeywordList(rawInt.codeKeywords, { upper: true })
          .map((k) => k.replace(/[^A-Z0-9]/g, ''))
          .filter((k) => k.length >= 2)
      : [...DEFAULT_COURSE_CLASSIFICATION.internship.codeKeywords];
  const intTitleKws =
    Array.isArray(rawInt.titleKeywords) || typeof rawInt.titleKeywords === 'string'
      ? sanitizeKeywordList(rawInt.titleKeywords, { upper: true })
      : [...DEFAULT_COURSE_CLASSIFICATION.internship.titleKeywords];
  const dueSemNum = Number(rawInt.dueBySemester);
  const dueBySemester =
    Number.isFinite(dueSemNum) && dueSemNum >= 0 && dueSemNum <= 10
      ? Math.round(dueSemNum)
      : DEFAULT_COURSE_CLASSIFICATION.internship.dueBySemester;

  return {
    universityPrefixes: rawPrefixes,
    allowAnyTwoLetterPrefix: rawCc.allowAnyTwoLetterPrefix !== false,
    foundationCategories,
    disciplineCategories,
    majorPoolCategories,
    projectCategories,
    vocationalMinorKeywords,
    vocationalSubjectCodes,
    level300Min,
    internship: {
      codeKeywords: intCodeKws,
      titleKeywords: intTitleKws,
      dueBySemester
    }
  };
};

const sanitizeKksLegacy = (rawKks) => {
  const rk = rawKks && typeof rawKks === 'object' ? rawKks : {};
  const semNum = Number(rk.semesterNumber);
  return {
    semesterNumber:
      Number.isFinite(semNum) && semNum >= 0 && semNum <= 8
        ? Math.round(semNum)
        : DEFAULT_KKS_CONFIG.semesterNumber,
    languageSubjectCodes:
      Array.isArray(rk.languageSubjectCodes) || typeof rk.languageSubjectCodes === 'string'
        ? sanitizeKeywordList(rk.languageSubjectCodes, { upper: true })
            .map((c) => c.replace(/[^A-Z0-9]/g, ''))
            .filter(Boolean)
        : [...DEFAULT_KKS_CONFIG.languageSubjectCodes],
    explicitCourseCodes:
      Array.isArray(rk.explicitCourseCodes) || typeof rk.explicitCourseCodes === 'string'
        ? sanitizeKeywordList(rk.explicitCourseCodes, { upper: true })
            .map((c) => c.replace(/[^A-Z0-9]/g, ''))
            .filter(Boolean)
        : [...DEFAULT_KKS_CONFIG.explicitCourseCodes],
    titleKeywords:
      Array.isArray(rk.titleKeywords) || typeof rk.titleKeywords === 'string'
        ? sanitizeKeywordList(rk.titleKeywords, { upper: false })
        : [...DEFAULT_KKS_CONFIG.titleKeywords]
  };
};

const sanitizeMandatoryRule = (item, validCategorySet, index = 0) => {
  if (!item || typeof item !== 'object') return null;
  const id = sanitizeSlugId(item.id || item.name, `mandatory_${index + 1}`);
  const name = String(item.name || id).trim().slice(0, 80) || id;
  const appliesToExit =
    item.appliesToExit === 'exit4Yr' || item.appliesToExit === 'both' ? item.appliesToExit : 'exit3Yr';
  const rawCats =
    Array.isArray(item.allowedCategories) || typeof item.allowedCategories === 'string'
      ? sanitizeKeywordList(item.allowedCategories, { upper: true })
          .map((c) => sanitizeCategoryCode(c))
          .filter((c) => c && (validCategorySet.size === 0 || validCategorySet.has(c)))
      : [];
  const minCoursesNum = Number(item.minCourses);
  const minCourses =
    Number.isFinite(minCoursesNum) && minCoursesNum >= 1 && minCoursesNum <= 20
      ? Math.round(minCoursesNum)
      : 1;
  const semNum = Number(item.targetSemester);
  const targetSemester =
    Number.isFinite(semNum) && semNum >= 0 && semNum <= 10 ? Math.round(semNum) : 0;

  const explicitCourseCodes = sanitizeKeywordList(item.explicitCourseCodes, { upper: true })
    .map((c) => c.replace(/[^A-Z0-9]/g, ''))
    .filter(Boolean);

  // Build auditable explicitCourseCodeMeta (sourceType: 'verified' | 'exception') kept synced with explicitCourseCodes
  const metaByCode = new Map();
  if (Array.isArray(item.explicitCourseCodeMeta)) {
    for (let i = 0; i < item.explicitCourseCodeMeta.length; i++) {
      const m = item.explicitCourseCodeMeta[i];
      if (!m || typeof m !== 'object') continue;
      const code = String(m.code || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (!code) continue;
      metaByCode.set(code, {
        code,
        sourceType: m.sourceType === 'exception' ? 'exception' : 'verified',
        note: String(m.note || '').trim().slice(0, 120)
      });
    }
  }
  const explicitCourseCodeMeta = explicitCourseCodes.map((code) => {
    const existing = metaByCode.get(code);
    if (existing) return existing;
    return { code, sourceType: 'verified', note: '' };
  });

  return {
    id,
    name,
    enabled: item.enabled !== false,
    appliesToExit,
    allowedCategories: rawCats, // [] = ANY category
    minCourses,
    targetSemester,
    subjectCodes: sanitizeKeywordList(item.subjectCodes, { upper: true })
      .map((c) => c.replace(/[^A-Z0-9]/g, ''))
      .filter(Boolean),
    explicitCourseCodes,
    explicitCourseCodeMeta,
    titleKeywords: sanitizeKeywordList(item.titleKeywords, { upper: false }),
    clauseLabel: String(item.clauseLabel || '').trim().slice(0, 80)
  };
};

const sanitizePathwayConfig = (rawPc) => {
  const out = {};
  for (const key of PATHWAY_KEYS) {
    const src = rawPc && typeof rawPc === 'object' ? rawPc[key] : null;
    out[key] = {
      enabled: src?.enabled !== false,
      label: String(src?.label || DEFAULT_PATHWAY_CONFIG[key].label).trim().slice(0, 80) || DEFAULT_PATHWAY_CONFIG[key].label
    };
  }
  return out;
};

const clampNum = (val, min, max, fallback = 0) => {
  const n = Number(val);
  if (!Number.isFinite(n)) return fallback;
  return Math.min(max, Math.max(min, n));
};

const sanitizeCustomPathways = (rawList) => {
  if (!Array.isArray(rawList)) return [];
  const reserved = new Set(PATHWAY_KEYS);
  const seen = new Set();
  const out = [];
  for (let i = 0; i < rawList.length; i++) {
    const item = rawList[i];
    if (!item || typeof item !== 'object') continue;
    const rawId = sanitizeSlugId(item.id || item.label, `custom_pw_${i + 1}`);
    let id = reserved.has(rawId) ? `custom_${rawId}` : rawId;
    let suffix = 2;
    while (seen.has(id) || reserved.has(id)) {
      id = `${rawId}_${suffix}`;
      suffix += 1;
    }
    seen.add(id);
    const label = String(item.label || id).trim().slice(0, 80) || id;
    const roleStyle =
      item.roleStyle === 'double_major' || item.roleStyle === 'multidisciplinary'
        ? item.roleStyle
        : 'major_minor';
    out.push({
      id,
      label,
      enabled: item.enabled !== false,
      minDisciplineTotal: clampNum(item.minDisciplineTotal, 0, 400, 0),
      includeInternship: Boolean(item.includeInternship),
      minMajorACredits: clampNum(item.minMajorACredits, 0, 400, 0),
      minMajorALevel300: Math.round(clampNum(item.minMajorALevel300, 0, 50, 0)),
      minMajorBCredits: clampNum(item.minMajorBCredits, 0, 300, 0),
      minThirdDiscCredits: clampNum(item.minThirdDiscCredits, 0, 200, 0),
      minOtherDiscCredits: clampNum(item.minOtherDiscCredits, 0, 200, 0),
      minDistinctDisciplines: Math.round(clampNum(item.minDistinctDisciplines, 1, 6, 1)),
      roleStyle
    });
  }
  return out;
};

const sanitizeRulePatch = (
  rawPatch,
  validFoundationCodes = ['AEC', 'MDC', 'VAC', 'SEC'],
  validPathwayKeys = PATHWAY_KEYS
) => {
  if (!rawPatch || typeof rawPatch !== 'object' || Array.isArray(rawPatch)) return {};
  const out = {};

  for (const [key, bounds] of Object.entries(NUMERIC_RULE_LIMITS)) {
    if (rawPatch[key] === undefined || rawPatch[key] === null || rawPatch[key] === '') continue;
    const num = Number(rawPatch[key]);
    if (!Number.isFinite(num)) continue;
    out[key] = Math.min(bounds[1], Math.max(bounds[0], num));
  }

  for (const boolKey of BOOLEAN_RULE_KEYS) {
    if (typeof rawPatch[boolKey] === 'boolean') {
      out[boolKey] = rawPatch[boolKey];
    }
  }

  for (const txtKey of TEXT_RULE_KEYS) {
    if (typeof rawPatch[txtKey] === 'string') {
      out[txtKey] = rawPatch[txtKey].trim().slice(0, 300);
    }
  }

  if (Array.isArray(rawPatch.disabledMandatoryRuleIds)) {
    out.disabledMandatoryRuleIds = sanitizeKeywordList(rawPatch.disabledMandatoryRuleIds, { upper: false })
      .map((id) => sanitizeSlugId(id, ''))
      .filter(Boolean);
  }

  if (Array.isArray(rawPatch.disabledPathwayKeys)) {
    const validPwSet = new Set(validPathwayKeys);
    out.disabledPathwayKeys = sanitizeKeywordList(rawPatch.disabledPathwayKeys, { upper: false })
      .filter((k) => validPwSet.has(k));
  }

  if (rawPatch.FOUNDATION_BREAKDOWN && typeof rawPatch.FOUNDATION_BREAKDOWN === 'object') {
    const allowedSet = new Set(validFoundationCodes);
    const fbOut = {};
    for (const [rawCat, v] of Object.entries(rawPatch.FOUNDATION_BREAKDOWN)) {
      const cat = sanitizeCategoryCode(rawCat);
      if (!cat || !allowedSet.has(cat)) continue;
      if (v === undefined || v === null || v === '') continue;
      const num = Number(v);
      if (Number.isFinite(num)) {
        fbOut[cat] = Math.min(200, Math.max(0, num));
      }
    }
    if (Object.keys(fbOut).length > 0) {
      out.FOUNDATION_BREAKDOWN = fbOut;
    }
  }

  return out;
};

const sanitizeCourseRestrictionRules = (rawList, validCategorySet = new Set()) => {
  if (!Array.isArray(rawList)) return [];
  const seenIds = new Set();
  const out = [];
  for (let i = 0; i < rawList.length; i++) {
    const item = rawList[i];
    if (!item || typeof item !== 'object') continue;
    const baseId = sanitizeSlugId(item.id || item.name, `restriction_${i + 1}`);
    let id = baseId;
    let suffix = 2;
    while (seenIds.has(id)) {
      id = `${baseId}_${suffix}`;
      suffix += 1;
    }
    seenIds.add(id);
    const name = String(item.name || id).trim().slice(0, 100) || id;
    const programmeSubjectCodes = sanitizeKeywordList(item.programmeSubjectCodes, { upper: true })
      .map((c) => c.replace(/[^A-Z0-9]/g, '').slice(0, 12))
      .filter(Boolean);
    const programmeNameKeywords = sanitizeKeywordList(item.programmeNameKeywords, { upper: true });
    const excludeProgrammeKeywords = sanitizeKeywordList(item.excludeProgrammeKeywords, { upper: true });
    const mode = item.mode === 'mutual_group' ? 'mutual_group' : 'pair';
    const restrictedCourseSubjectCodes = sanitizeKeywordList(item.restrictedCourseSubjectCodes, { upper: true })
      .map((c) => c.replace(/[^A-Z0-9]/g, '').slice(0, 12))
      .filter(Boolean);
    const restrictedProgrammeNameKeywords = sanitizeKeywordList(item.restrictedProgrammeNameKeywords, { upper: true });
    const restrictedExcludeProgrammeKeywords = sanitizeKeywordList(item.restrictedExcludeProgrammeKeywords, { upper: true });
    const groupMembers = sanitizeKeywordList(item.groupMembers, { upper: true })
      .map((tok) =>
        tok
          .split('/')
          .map((p) => p.replace(/[^A-Z0-9]/g, '').slice(0, 12))
          .filter(Boolean)
          .join('/')
      )
      .filter(Boolean);
    const restrictedCourseCategories = (
      Array.isArray(item.restrictedCourseCategories) || typeof item.restrictedCourseCategories === 'string'
        ? sanitizeKeywordList(item.restrictedCourseCategories, { upper: true })
            .map((c) => sanitizeCategoryCode(c))
            .filter((c) => c && (validCategorySet.size === 0 || validCategorySet.has(c)))
        : []
    );
    const excludeCourseCategories = (
      Array.isArray(item.excludeCourseCategories) || typeof item.excludeCourseCategories === 'string'
        ? sanitizeKeywordList(item.excludeCourseCategories, { upper: true })
            .map((c) => sanitizeCategoryCode(c))
            .filter((c) => c && (validCategorySet.size === 0 || validCategorySet.has(c)))
        : item.id === 'eng_no_fng'
          ? ['AEC']
          : []
    );
    const applyToStreams = (
      Array.isArray(item.applyToStreams) || typeof item.applyToStreams === 'string'
        ? sanitizeKeywordList(item.applyToStreams, { upper: true })
            .map((s) => sanitizeStreamId(s))
            .filter(Boolean)
        : []
    );
    const applyToSemesters = Array.from(
      new Set(
        (Array.isArray(item.applyToSemesters)
          ? item.applyToSemesters
          : typeof item.applyToSemesters === 'string'
            ? item.applyToSemesters.split(/[\s,;]+/)
            : []
        )
          .map((n) => Math.round(Number(n)))
          .filter((n) => Number.isFinite(n) && n >= 1 && n <= 10)
      )
    ).sort((a, b) => a - b);
    const legacyEngUnchanged =
      item.id === 'eng_no_fng' &&
      item.mode === undefined &&
      item.bidirectional === false &&
      item.excludeCourseCategories === undefined;
    out.push({
      id,
      name,
      enabled: item.enabled !== false,
      mode,
      programmeSubjectCodes,
      programmeNameKeywords,
      excludeProgrammeKeywords,
      restrictedCourseSubjectCodes,
      restrictedProgrammeNameKeywords,
      restrictedExcludeProgrammeKeywords,
      groupMembers,
      restrictedCourseCategories,
      excludeCourseCategories,
      applyToStreams,
      applyToSemesters,
      blocksExit: Boolean(item.blocksExit),
      bidirectional: legacyEngUnchanged ? false : item.bidirectional !== false,
      clauseLabel: String(item.clauseLabel || '').trim().slice(0, 100),
      note: String(item.note || '').trim().slice(0, 300)
    });
  }
  return out;
};

/** Semesters 1-8 are the ones the course parser can recognise from term names and course codes. */
export const SEMESTER_PAPER_RULE_SEMESTERS = [1, 2, 3, 4, 5, 6, 7, 8];

/**
 * Kannur University FYUGP regulation, Section 15 course distribution table (Semesters I-VI).
 * The regulation lets foundation courses be taken in other semesters too (Cl. 14.8.1), so
 * categories missing from a semester are left unchecked rather than set to 0.
 */
export const KANNUR_FYUGP_SEMESTER_PAPER_COUNTS = {
  1: { DSC: '3', AEC: '2', MDC: '1' },
  2: { DSC: '3', AEC: '2', MDC: '1' },
  3: { DSC: '4', MDC: '1', VAC: '1' },
  4: { DSC: '3', SEC: '1', VAC: '2' },
  5: { DSC: '3', DSE: '2', SEC: '1' },
  6: { DSC: '3', DSE: '2', SEC: '1' }
};

/**
 * Parses one semester paper count: "2" (exactly 2), "1-2" (range), "2+" (at least 2), "0" (none allowed).
 * Returns { min, max, text } (max is Infinity for "2+"), or null when blank / not understood.
 */
export const parsePaperCountRule = (raw = '') => {
  const s = String(raw ?? '').trim().replace(/\s+/g, '').replace(/[\u2013\u2014]/g, '-');
  let m = s.match(/^(\d{1,2})$/);
  if (m) {
    const n = Number(m[1]);
    return { min: n, max: n, text: String(n) };
  }
  m = s.match(/^(\d{1,2})\+$/);
  if (m) return { min: Number(m[1]), max: Infinity, text: `${Number(m[1])}+` };
  m = s.match(/^(\d{1,2})-(\d{1,2})$/);
  if (m) {
    const min = Number(m[1]);
    const max = Number(m[2]);
    if (min > max) return null;
    return { min, max, text: min === max ? String(min) : `${min}-${max}` };
  }
  return null;
};

const sanitizeSemesterPaperGrid = (rawGrid, validCategorySet) => {
  const out = {};
  if (!rawGrid || typeof rawGrid !== 'object' || Array.isArray(rawGrid)) return out;
  for (const sem of SEMESTER_PAPER_RULE_SEMESTERS) {
    const rawRow = rawGrid[sem];
    if (!rawRow || typeof rawRow !== 'object') continue;
    const row = {};
    for (const [rawCat, rawVal] of Object.entries(rawRow)) {
      const cat = sanitizeCategoryCode(rawCat);
      const parsed = parsePaperCountRule(rawVal);
      if (cat && validCategorySet.has(cat) && parsed) row[cat] = parsed.text;
    }
    if (Object.keys(row).length > 0) out[sem] = row;
  }
  return out;
};

/**
 * Student situations that an exception can depend on. All are detected from the student's own records
 * except prn_list: its PRNs are saved under the exception's id in the encrypted PRN permissions store,
 * never in this profile, because this store is unencrypted and exportable.
 */
export const SEMESTER_PAPER_EXCEPTION_SITUATIONS = {
  any: 'Any situation',
  programme_change: 'Changed programme / major',
  college_transfer: 'Transferred college',
  double_major: 'Double major pathway',
  prn_list: 'Listed students by PRN (e.g. differently abled)'
};

/** PRN permission rule id for semester paper counts; semester 0 covers every semester. */
export const semesterPaperPermissionId = (semester = 0) =>
  semester > 0 ? `semester_paper_count_s${semester}` : 'semester_paper_count';

/** An exception must single out some students; otherwise it would silently replace the rule for everyone. */
export const hasSemesterPaperExceptionCondition = (ex) =>
  Boolean(ex) &&
  ((ex.situation && ex.situation !== 'any') ||
    [ex.applyToStreams, ex.programmeSubjectCodes, ex.admissionYears].some((l) => Array.isArray(l) && l.length > 0));

const sanitizeSemesterPaperExceptions = (rawList, validCategorySet) => {
  if (!Array.isArray(rawList)) return [];
  const seenIds = new Set();
  const out = [];
  for (let i = 0; i < rawList.length; i++) {
    const item = rawList[i];
    if (!item || typeof item !== 'object') continue;
    const baseId = sanitizeSlugId(item.id || item.name, `paper_exception_${i + 1}`);
    let id = baseId;
    for (let suffix = 2; seenIds.has(id); suffix++) id = `${baseId}_${suffix}`;
    seenIds.add(id);
    const list = (val) => (Array.isArray(val) ? val : []);
    out.push({
      id,
      name: String(item.name || '').trim().slice(0, 100) || 'Exception',
      enabled: item.enabled !== false,
      situation: Object.hasOwn(SEMESTER_PAPER_EXCEPTION_SITUATIONS, item.situation) ? item.situation : 'any',
      applyToStreams: list(item.applyToStreams).map((s) => sanitizeStreamId(s)).filter(Boolean),
      applyToSemesters: SEMESTER_PAPER_RULE_SEMESTERS.filter((sem) => list(item.applyToSemesters).map(Number).includes(sem)),
      programmeSubjectCodes: list(item.programmeSubjectCodes).map((c) => sanitizeCategoryCode(c)).filter(Boolean),
      admissionYears: list(item.admissionYears).map((y) => String(y).trim()).filter((y) => /^20\d{2}$/.test(y)),
      effect: item.effect === 'counts' ? 'counts' : 'exempt',
      counts: sanitizeSemesterPaperGrid({ 1: item.counts }, validCategorySet)[1] || {},
      // Waive the credits of foundation papers these students need not take (foundation target only,
      // or the 3-/4-year degree totals as well)
      waiveCredits: item.waiveCredits === true,
      waiveDegreeTotal: item.waiveCredits === true && item.waiveDegreeTotal === true,
      clauseLabel: String(item.clauseLabel || '').trim().slice(0, 100)
    });
  }
  return out;
};

/**
 * Semester-wise paper counts: base[semester][category] = "2" | "1-2" | "2+".
 * streams[streamId] holds the same grid; a filled cell there replaces the base cell for that stream.
 */
const sanitizeSemesterPaperRules = (raw, validCategorySet) => {
  const src = raw && typeof raw === 'object' && !Array.isArray(raw) ? raw : {};
  const streams = {};
  if (src.streams && typeof src.streams === 'object' && !Array.isArray(src.streams)) {
    for (const [rawId, rawGrid] of Object.entries(src.streams)) {
      const sId = sanitizeStreamId(rawId);
      const grid = sId ? sanitizeSemesterPaperGrid(rawGrid, validCategorySet) : {};
      if (Object.keys(grid).length > 0) streams[sId] = grid;
    }
  }
  return {
    enabled: src.enabled !== false,
    blocksExit: src.blocksExit === true,
    base: sanitizeSemesterPaperGrid(src.base, validCategorySet),
    streams,
    exceptions: sanitizeSemesterPaperExceptions(src.exceptions, validCategorySet)
  };
};

export const sanitizeFyugpRulesConfig = (input = null) => {
  const raw = input && typeof input === 'object' && !Array.isArray(input) ? correctOldDefaults(input) : null;
  if (!raw) {
    return {
      version: 2,
      rulesRevision: RULES_REVISION,
      id: DEFAULT_PROFILE_ID,
      universityName: 'Kannur University',
      schemeName: 'FYUGP 2024 Regulations',
      streams: DEFAULT_STREAMS.map((s) => ({ ...s, keywords: [...s.keywords] })),
      courseClassification: cloneCourseClassification(DEFAULT_COURSE_CLASSIFICATION),
      mandatoryCourses: cloneMandatoryCourses(DEFAULT_MANDATORY_COURSES),
      courseRestrictionRules: cloneCourseRestrictionRules(DEFAULT_COURSE_RESTRICTION_RULES),
      semesterPaperRules: { enabled: true, blocksExit: false, base: {}, streams: {}, exceptions: [] },
      pathwayConfig: clonePathwayConfig(DEFAULT_PATHWAY_CONFIG),
      customPathways: [],
      baseRules: cloneBaseRules(DEFAULT_BASE_RULES),
      streamOverrides: {},
      kks: sanitizeKksLegacy(DEFAULT_KKS_CONFIG)
    };
  }

  const id = sanitizeSlugId(raw.id || raw.universityName, DEFAULT_PROFILE_ID);
  const universityName = String(raw.universityName || 'Kannur University').trim().slice(0, 80) || 'Kannur University';
  const schemeName = String(raw.schemeName || 'FYUGP 2024 Regulations').trim().slice(0, 80) || 'UG Regulations';

  // 1. Streams
  const seenIds = new Set();
  const rawStreams = Array.isArray(raw.streams) ? raw.streams : DEFAULT_STREAMS;
  const streams = [];
  for (let i = 0; i < rawStreams.length; i++) {
    const item = rawStreams[i];
    if (!item || typeof item !== 'object') continue;
    const sId = sanitizeStreamId(item.id);
    if (!sId || sId.length < 2 || seenIds.has(sId)) continue;
    seenIds.add(sId);
    const keywords = sanitizeKeywordList(item.keywords, { upper: true });
    if (keywords.length === 0) keywords.push(sId);
    const color = STREAM_COLOR_PALETTES[item.color] ? item.color : 'slate';
    streams.push({
      id: sId,
      label: String(item.label || sId).trim().slice(0, 60) || sId,
      keywords,
      color,
      enabled: item.enabled !== false
    });
  }
  if (streams.length === 0) {
    for (const s of DEFAULT_STREAMS) {
      streams.push({ ...s, keywords: [...s.keywords] });
    }
  }

  // 2. Course classification
  const courseClassification = sanitizeCourseClassification(raw.courseClassification);
  const validFoundationCodes = courseClassification.foundationCategories.map((c) => c.code);
  const validCategorySet = new Set([
    ...validFoundationCodes,
    ...courseClassification.disciplineCategories
  ]);

  // 3. Mandatory course rules (supports explicit empty array [] for zero mandatory rules,
  //    or synthesizes default kks_mdc from legacy raw.kks when mandatoryCourses is absent)
  const legacyKks = sanitizeKksLegacy(raw.kks);
  let mandatoryCourses = [];
  if (Array.isArray(raw.mandatoryCourses)) {
    const seenRuleIds = new Set();
    for (let i = 0; i < raw.mandatoryCourses.length; i++) {
      const cleanedRule = sanitizeMandatoryRule(raw.mandatoryCourses[i], validCategorySet, i);
      if (!cleanedRule) continue;
      let uniqueId = cleanedRule.id;
      let suffix = 2;
      while (seenRuleIds.has(uniqueId)) {
        uniqueId = `${cleanedRule.id}_${suffix}`;
        suffix += 1;
      }
      cleanedRule.id = uniqueId;
      seenRuleIds.add(uniqueId);
      mandatoryCourses.push(cleanedRule);
    }
  } else {
    mandatoryCourses = [
      {
        id: 'kks_mdc',
        name: 'Kerala Knowledge System (KKS)',
        enabled: true,
        appliesToExit: 'exit3Yr',
        allowedCategories: validCategorySet.has('MDC') ? ['MDC'] : [],
        minCourses: 1,
        targetSemester: legacyKks.semesterNumber,
        subjectCodes: [...legacyKks.languageSubjectCodes],
        explicitCourseCodes: [...legacyKks.explicitCourseCodes],
        titleKeywords: [...legacyKks.titleKeywords],
        clauseLabel: 'Cl. 3.21 / 14.8.1'
      }
    ];
  }

  // Keep legacy kks object synced with kks_mdc rule if present;
  // if caller spread DEFAULT_FYUGP_RULES_CONFIG and only modified raw.kks, honor raw.kks!
  const kksIdx = mandatoryCourses.findIndex((r) => r.id === 'kks_mdc');
  const kksRule = kksIdx >= 0 ? mandatoryCourses[kksIdx] : null;
  const kksRuleMatchesDefault =
    kksRule &&
    kksRule.targetSemester === DEFAULT_KKS_CONFIG.semesterNumber &&
    JSON.stringify(kksRule.explicitCourseCodes) === JSON.stringify(DEFAULT_KKS_CONFIG.explicitCourseCodes) &&
    JSON.stringify(kksRule.subjectCodes) === JSON.stringify(DEFAULT_KKS_CONFIG.languageSubjectCodes) &&
    JSON.stringify(kksRule.titleKeywords) === JSON.stringify(DEFAULT_KKS_CONFIG.titleKeywords);
  const rawKksModified =
    raw.kks &&
    typeof raw.kks === 'object' &&
    (legacyKks.semesterNumber !== DEFAULT_KKS_CONFIG.semesterNumber ||
      JSON.stringify(legacyKks.explicitCourseCodes) !== JSON.stringify(DEFAULT_KKS_CONFIG.explicitCourseCodes) ||
      JSON.stringify(legacyKks.languageSubjectCodes) !== JSON.stringify(DEFAULT_KKS_CONFIG.languageSubjectCodes) ||
      JSON.stringify(legacyKks.titleKeywords) !== JSON.stringify(DEFAULT_KKS_CONFIG.titleKeywords));

  if (kksRule && kksRuleMatchesDefault && rawKksModified) {
    mandatoryCourses[kksIdx] = {
      ...kksRule,
      targetSemester: legacyKks.semesterNumber,
      subjectCodes: [...legacyKks.languageSubjectCodes],
      explicitCourseCodes: [...legacyKks.explicitCourseCodes],
      titleKeywords: [...legacyKks.titleKeywords]
    };
  }

  const finalKksRule = kksIdx >= 0 ? mandatoryCourses[kksIdx] : null;
  const kks = finalKksRule
    ? {
        semesterNumber: finalKksRule.targetSemester,
        languageSubjectCodes: [...finalKksRule.subjectCodes],
        explicitCourseCodes: [...finalKksRule.explicitCourseCodes],
        titleKeywords: [...finalKksRule.titleKeywords]
      }
    : legacyKks;

  // 4. Pathway config & custom university pathways
  const pathwayConfig = sanitizePathwayConfig(raw.pathwayConfig);
  const customPathways = sanitizeCustomPathways(raw.customPathways);
  const validPathwayKeys = [...PATHWAY_KEYS, ...customPathways.map((cp) => cp.id)];

  // 5. Base rules (sync FOUNDATION_BREAKDOWN & INTERNSHIP_DUE_BY_SEMESTER)
  const basePatch = sanitizeRulePatch(raw.baseRules, validFoundationCodes, validPathwayKeys);
  const syncedBreakdown = {};
  for (let i = 0; i < courseClassification.foundationCategories.length; i++) {
    const fc = courseClassification.foundationCategories[i];
    syncedBreakdown[fc.code] =
      basePatch.FOUNDATION_BREAKDOWN && basePatch.FOUNDATION_BREAKDOWN[fc.code] !== undefined
        ? basePatch.FOUNDATION_BREAKDOWN[fc.code]
        : fc.minCredits;
  }
  const hasExplicitBaseIntDue = basePatch.INTERNSHIP_DUE_BY_SEMESTER !== undefined;
  const hasExplicitClassIntDue =
    raw.courseClassification?.internship &&
    raw.courseClassification.internship.dueBySemester !== undefined;
  const syncedIntDue = hasExplicitBaseIntDue
    ? Math.round(basePatch.INTERNSHIP_DUE_BY_SEMESTER)
    : hasExplicitClassIntDue
      ? courseClassification.internship.dueBySemester
      : DEFAULT_BASE_RULES.INTERNSHIP_DUE_BY_SEMESTER;
  courseClassification.internship.dueBySemester = syncedIntDue;

  const syncedFastTrack4Yr =
    basePatch.FAST_TRACK_4YR_SEMESTERS !== undefined
      ? Math.round(basePatch.FAST_TRACK_4YR_SEMESTERS)
      : basePatch.FAST_TRACK_SEMESTERS !== undefined
        ? Math.round(basePatch.FAST_TRACK_SEMESTERS)
        : DEFAULT_BASE_RULES.FAST_TRACK_4YR_SEMESTERS;

  const baseRules = {
    ...cloneBaseRules(DEFAULT_BASE_RULES),
    ...basePatch,
    FAST_TRACK_4YR_SEMESTERS: syncedFastTrack4Yr,
    FAST_TRACK_SEMESTERS: syncedFastTrack4Yr,
    INTERNSHIP_DUE_BY_SEMESTER: syncedIntDue,
    FOUNDATION_BREAKDOWN: syncedBreakdown
  };

  // Sync KKS_REQUIRED <-> disabledMandatoryRuleIds for baseRules
  const baseDisabled = new Set(baseRules.disabledMandatoryRuleIds || []);
  if (basePatch.KKS_REQUIRED === false && !baseDisabled.has('kks_mdc')) {
    baseDisabled.add('kks_mdc');
  } else if (basePatch.KKS_REQUIRED === true && !Array.isArray(basePatch.disabledMandatoryRuleIds)) {
    baseDisabled.delete('kks_mdc');
  }
  baseRules.disabledMandatoryRuleIds = Array.from(baseDisabled);
  baseRules.KKS_REQUIRED = !baseDisabled.has('kks_mdc');

  // 6. Per-stream overrides (only keep valid partial patches)
  const streamOverrides = {};
  if (raw.streamOverrides && typeof raw.streamOverrides === 'object' && !Array.isArray(raw.streamOverrides)) {
    for (const [rawId, rawOverride] of Object.entries(raw.streamOverrides)) {
      const sId = sanitizeStreamId(rawId);
      if (!sId) continue;
      const patch = sanitizeRulePatch(rawOverride, validFoundationCodes, validPathwayKeys);
      if (Object.keys(patch).length > 0) {
        streamOverrides[sId] = patch;
      }
    }
  }

  // 3b. Course restriction rules (auto-seed Kannur default rule when absent on Kannur profiles)
  const courseRestrictionRules = Array.isArray(raw.courseRestrictionRules)
    ? sanitizeCourseRestrictionRules(raw.courseRestrictionRules, validCategorySet)
    : id === DEFAULT_PROFILE_ID || /kannur/i.test(universityName)
      ? cloneCourseRestrictionRules(DEFAULT_COURSE_RESTRICTION_RULES)
      : [];

  return {
    version: 2,
    rulesRevision: RULES_REVISION,
    id,
    universityName,
    schemeName,
    streams,
    courseClassification,
    mandatoryCourses,
    courseRestrictionRules,
    semesterPaperRules: sanitizeSemesterPaperRules(raw.semesterPaperRules, validCategorySet),
    pathwayConfig,
    customPathways,
    baseRules,
    streamOverrides,
    kks
  };
};

export const resolveStreamRules = (config = null, streamTag = '') => {
  const cfg = config ? config : getActiveFyugpRulesConfig();
  const base = cloneBaseRules(cfg?.baseRules || DEFAULT_BASE_RULES);
  const tag = sanitizeStreamId(streamTag);
  const override = tag && cfg?.streamOverrides ? cfg.streamOverrides[tag] : null;
  const merged =
    override && typeof override === 'object'
      ? {
          ...base,
          ...override,
          FOUNDATION_BREAKDOWN: {
            ...base.FOUNDATION_BREAKDOWN,
            ...(override.FOUNDATION_BREAKDOWN || {})
          }
        }
      : base;

  // Ensure disabledMandatoryRuleIds and legacy KKS_REQUIRED stay perfectly in sync
  const disabledSet = new Set(
    Array.isArray(override?.disabledMandatoryRuleIds)
      ? override.disabledMandatoryRuleIds
      : Array.isArray(base.disabledMandatoryRuleIds)
        ? base.disabledMandatoryRuleIds
        : []
  );
  if (override?.KKS_REQUIRED === false) {
    disabledSet.add('kks_mdc');
  } else if (override?.KKS_REQUIRED === true && !Array.isArray(override?.disabledMandatoryRuleIds)) {
    disabledSet.delete('kks_mdc');
  }
  merged.disabledMandatoryRuleIds = Array.from(disabledSet);
  merged.KKS_REQUIRED = !disabledSet.has('kks_mdc');

  merged.disabledPathwayKeys = Array.isArray(override?.disabledPathwayKeys)
    ? [...override.disabledPathwayKeys]
    : Array.isArray(base.disabledPathwayKeys)
      ? [...base.disabledPathwayKeys]
      : [];

  const effFt4 =
    override?.FAST_TRACK_4YR_SEMESTERS !== undefined
      ? override.FAST_TRACK_4YR_SEMESTERS
      : override?.FAST_TRACK_SEMESTERS !== undefined
        ? override.FAST_TRACK_SEMESTERS
        : merged.FAST_TRACK_4YR_SEMESTERS ?? merged.FAST_TRACK_SEMESTERS ?? 7;
  merged.FAST_TRACK_4YR_SEMESTERS = effFt4;
  merged.FAST_TRACK_SEMESTERS = effFt4;

  return merged;
};

/**
 * Returns a clean, deduplicated University Profile JSON object for export
 * (omits the redundant legacy top-level `kks` mirror since `mandatoryCourses` is authoritative).
 */
export const exportCleanUniversityProfileJson = (config) => {
  const clean = sanitizeFyugpRulesConfig(config);
  const { kks: _legacyKks, ...deduplicated } = clean;
  return deduplicated;
};

export const getStreamBadgeStyle = (tag = '', config = null) => {
  const clean = String(tag || '').trim().toUpperCase();
  const cfg = config || getActiveFyugpRulesConfig();
  const match = Array.isArray(cfg?.streams)
    ? cfg.streams.find((s) => s.id === clean)
    : null;
  const paletteKey = match?.color && STREAM_COLOR_PALETTES[match.color] ? match.color : 'slate';
  const palette = STREAM_COLOR_PALETTES[paletteKey];
  return { bg: palette.bg, border: palette.border, color: palette.color };
};

export const createUniversityProfile = (
  name = 'New University',
  { schemeName = 'UG Regulations', template = 'generic_nep', baseProfile = null } = {}
) => {
  const cleanName = String(name || 'New University').trim().slice(0, 80) || 'New University';
  const cleanScheme = String(schemeName || 'UG Regulations').trim().slice(0, 80) || 'UG Regulations';
  const id = `${sanitizeSlugId(cleanName, 'univ')}_${Date.now().toString(36).slice(-4)}`;

  if (template === 'clone' && baseProfile) {
    return cloneUniversityProfile(baseProfile, cleanName, cleanScheme);
  }

  if (template === 'kannur') {
    return sanitizeFyugpRulesConfig({
      ...DEFAULT_FYUGP_RULES_CONFIG,
      id,
      universityName: cleanName,
      schemeName: cleanScheme
    });
  }

  if (template === 'blank') {
    return sanitizeFyugpRulesConfig({
      id,
      universityName: cleanName,
      schemeName: cleanScheme,
      streams: [
        { id: 'FYUGP', label: 'Regular UG', keywords: ['FYUGP', 'REGULAR', 'UG'], color: 'sky', enabled: true }
      ],
      courseClassification: {
        universityPrefixes: [],
        allowAnyTwoLetterPrefix: true,
        foundationCategories: [
          { code: 'AEC', label: 'Ability Enhancement Course', minCredits: 8, courseCredits: 2, aliases: ['AECC'] },
          { code: 'VAC', label: 'Value Added Course', minCredits: 6, courseCredits: 2, aliases: [] }
        ],
        disciplineCategories: ['DSC', 'DSE', 'CORE', 'ELEC', 'PROJ'],
        majorPoolCategories: ['DSC', 'DSE', 'CORE', 'ELEC'],
        level300Min: 300,
        internship: {
          codeKeywords: ['INTERN', 'INT', 'OJT'],
          titleKeywords: ['INTERNSHIP', 'ON THE JOB TRAINING'],
          dueBySemester: 5
        }
      },
      mandatoryCourses: [],
      courseRestrictionRules: [],
      pathwayConfig: clonePathwayConfig(DEFAULT_PATHWAY_CONFIG),
      baseRules: {
        ...cloneBaseRules(DEFAULT_BASE_RULES),
        FOUNDATION_TOTAL_CREDITS: 14,
        FOUNDATION_BREAKDOWN: { AEC: 8, VAC: 6 },
        EXIT_3YR_MIN_CREDITS: 120,
        EXIT_4YR_MIN_CREDITS: 160,
        EXIT_4YR_SEM78_CREDITS: 40,
        DISCIPLINE_3YR_MIN_CREDITS: 84,
        MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP: 86,
        ENABLE_4YR_EXIT: true,
        ENABLE_HONOURS_ENTRY: true,
        ENABLE_RESEARCH_ENTRY: false,
        HONOURS_RULE_LABEL: 'Honours Gate',
        DOUBLE_MAJOR_RULE_LABEL: 'Double Major Note',
        RESEARCH_SCORE_RULE_LABEL: 'Research Score Gate'
      },
      streamOverrides: {}
    });
  }

  // Default: 'generic_nep' multi-university NEP 2020 starter (mandatory in VAC, NOT MDC!)
  return sanitizeFyugpRulesConfig({
    id,
    universityName: cleanName,
    schemeName: cleanScheme,
    streams: [
      { id: 'SLL', label: 'Open / Distance / Private', keywords: ['SLL', 'PRIVATE', 'DISTANCE', 'ODL'], color: 'rose', enabled: true },
      { id: 'FYIMP', label: '5-Year Integrated', keywords: ['FYIMP', 'FIVE YEAR INTEGRATED', 'INTEGRATED'], color: 'violet', enabled: true },
      { id: 'FYUGP', label: '4-Year UG (NEP)', keywords: ['FYUGP', 'NEP', 'FOUR YEAR', 'REGULAR'], color: 'sky', enabled: true }
    ],
    courseClassification: {
      universityPrefixes: [],
      allowAnyTwoLetterPrefix: true,
      foundationCategories: [
        { code: 'AEC', label: 'Ability Enhancement Course', minCredits: 8, courseCredits: 2, aliases: ['AECC', 'MIL'] },
        { code: 'MDC', label: 'Multidisciplinary Course', minCredits: 9, courseCredits: 3, aliases: ['IDC', 'OEC'] },
        { code: 'VAC', label: 'Value Added Course', minCredits: 6, courseCredits: 2, aliases: [] },
        { code: 'SEC', label: 'Skill Enhancement Course', minCredits: 9, courseCredits: 3, aliases: [] },
        { code: 'GE', label: 'Generic Elective', minCredits: 8, courseCredits: 4, aliases: [] }
      ],
      disciplineCategories: ['DSC', 'DSE', 'CORE', 'ELEC', 'CAP', 'PRO', 'RES', 'PRJ', 'DIS'],
      majorPoolCategories: ['DSC', 'DSE', 'CORE', 'ELEC'],
      level300Min: 300,
      internship: {
        codeKeywords: ['INTERN', 'INT', 'OJT', 'APPRENTICE'],
        titleKeywords: ['INTERNSHIP', 'ON THE JOB TRAINING', 'FIELD WORK'],
        dueBySemester: 5
      }
    },
    mandatoryCourses: [
      {
        id: 'env_studies_vac',
        name: 'Environmental Studies (VAC)',
        enabled: true,
        appliesToExit: 'exit3Yr',
        allowedCategories: ['VAC'],
        minCourses: 1,
        targetSemester: 0,
        subjectCodes: ['ENV', 'EVS'],
        explicitCourseCodes: [],
        titleKeywords: ['ENVIRONMENTAL', 'ENVIRONMENT STUDIES', 'EVS'],
        clauseLabel: 'NEP Mandatory VAC'
      }
    ],
    courseRestrictionRules: [],
    pathwayConfig: clonePathwayConfig(DEFAULT_PATHWAY_CONFIG),
    baseRules: {
      ...cloneBaseRules(DEFAULT_BASE_RULES),
      FOUNDATION_TOTAL_CREDITS: 40,
      FOUNDATION_BREAKDOWN: { AEC: 8, MDC: 9, VAC: 6, SEC: 9, GE: 8 },
      EXIT_3YR_MIN_CREDITS: 120,
      EXIT_4YR_MIN_CREDITS: 160,
      EXIT_4YR_SEM78_CREDITS: 40,
      DISCIPLINE_3YR_MIN_CREDITS: 78,
      MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP: 80,
      HONOURS_RULE_LABEL: 'University Honours Gate',
      DOUBLE_MAJOR_RULE_LABEL: 'Double Major Progression Rule',
      RESEARCH_SCORE_RULE_LABEL: 'Research Eligibility Score Gate'
    },
    streamOverrides: {}
  });
};

export const cloneUniversityProfile = (profile, newName = '', newSchemeName = '') => {
  const base = sanitizeFyugpRulesConfig(profile || DEFAULT_FYUGP_RULES_CONFIG);
  const universityName = String(newName || `${base.universityName} (Copy)`).trim().slice(0, 80);
  const schemeName = String(newSchemeName || base.schemeName).trim().slice(0, 80);
  const id = `${sanitizeSlugId(universityName, 'univ')}_${Date.now().toString(36).slice(-4)}`;
  return sanitizeFyugpRulesConfig({
    ...base,
    id,
    universityName,
    schemeName
  });
};

let memoryCachedStore = null;

const createDefaultProfilesStore = () => {
  const kannur = sanitizeFyugpRulesConfig(DEFAULT_FYUGP_RULES_CONFIG);
  return {
    version: 2,
    activeProfileId: kannur.id,
    profiles: [kannur]
  };
};

const sanitizeProfilesStore = (rawStore) => {
  if (!rawStore || typeof rawStore !== 'object' || !Array.isArray(rawStore.profiles)) {
    return createDefaultProfilesStore();
  }
  const seenIds = new Set();
  const profiles = [];
  for (let i = 0; i < rawStore.profiles.length; i++) {
    const cleaned = sanitizeFyugpRulesConfig(rawStore.profiles[i]);
    let uniqueId = cleaned.id;
    let counter = 2;
    while (seenIds.has(uniqueId)) {
      uniqueId = `${cleaned.id}_${counter}`;
      counter += 1;
    }
    cleaned.id = uniqueId;
    seenIds.add(uniqueId);
    profiles.push(cleaned);
  }
  if (profiles.length === 0) {
    return createDefaultProfilesStore();
  }
  const activeProfileId = seenIds.has(rawStore.activeProfileId)
    ? rawStore.activeProfileId
    : profiles[0].id;
  return {
    version: 2,
    activeProfileId,
    profiles
  };
};

const dispatchRulesUpdated = (detail = {}) => {
  try {
    if (typeof window !== 'undefined' && typeof window.dispatchEvent === 'function') {
      window.dispatchEvent(new CustomEvent(FYUGP_RULES_UPDATED_EVENT, { detail }));
    }
  } catch {
    // Ignore dispatch errors in non-browser contexts
  }
};

const persistProfilesStore = (store, detail = {}) => {
  const cleanStore = sanitizeProfilesStore(store);
  memoryCachedStore = cleanStore;
  const active =
    cleanStore.profiles.find((p) => p.id === cleanStore.activeProfileId) || cleanStore.profiles[0];
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(FYUGP_PROFILES_STORAGE_KEY, JSON.stringify(cleanStore));
      // Mirror active profile to v1 key for smooth downgrade/legacy listener compatibility
      window.localStorage.setItem(FYUGP_RULES_STORAGE_KEY, JSON.stringify(active));
    }
  } catch {
    // Ignore storage errors
  }
  dispatchRulesUpdated({ version: 2, activeProfileId: cleanStore.activeProfileId, ...detail });
  return cleanStore;
};

export const loadUniversityProfilesStore = () => {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      const rawV2 = window.localStorage.getItem(FYUGP_PROFILES_STORAGE_KEY);
      if (rawV2) {
        const cleanStore = sanitizeProfilesStore(JSON.parse(rawV2));
        memoryCachedStore = cleanStore;
        return cleanStore;
      }
      // Seamless auto-migration from legacy single-profile v1 storage
      const rawV1 = window.localStorage.getItem(FYUGP_RULES_STORAGE_KEY);
      if (rawV1) {
        const migrated = sanitizeFyugpRulesConfig(JSON.parse(rawV1));
        const store = {
          version: 2,
          activeProfileId: migrated.id,
          profiles: [migrated]
        };
        memoryCachedStore = store;
        window.localStorage.setItem(FYUGP_PROFILES_STORAGE_KEY, JSON.stringify(store));
        return store;
      }
    }
  } catch {
    // Fallback to defaults
  }
  const defaultStore = createDefaultProfilesStore();
  memoryCachedStore = defaultStore;
  return defaultStore;
};

export const saveUniversityProfilesStore = (store) => persistProfilesStore(store);

export const setActiveUniversityProfile = (profileId) => {
  const store = memoryCachedStore || loadUniversityProfilesStore();
  if (!store.profiles.some((p) => p.id === profileId)) {
    return store;
  }
  return persistProfilesStore({ ...store, activeProfileId: profileId }, { switched: true });
};

export const upsertUniversityProfile = (profile, { makeActive = true } = {}) => {
  const store = memoryCachedStore || loadUniversityProfilesStore();
  const cleanProfile = sanitizeFyugpRulesConfig(profile);
  const idx = store.profiles.findIndex((p) => p.id === cleanProfile.id);
  const nextProfiles =
    idx >= 0
      ? store.profiles.map((p, i) => (i === idx ? cleanProfile : p))
      : [...store.profiles, cleanProfile];
  return persistProfilesStore({
    ...store,
    profiles: nextProfiles,
    activeProfileId: makeActive ? cleanProfile.id : store.activeProfileId
  });
};

export const deleteUniversityProfile = (profileId) => {
  const store = memoryCachedStore || loadUniversityProfilesStore();
  if (store.profiles.length <= 1) return store;
  const nextProfiles = store.profiles.filter((p) => p.id !== profileId);
  const nextActiveId =
    store.activeProfileId === profileId ? nextProfiles[0].id : store.activeProfileId;
  return persistProfilesStore(
    { ...store, profiles: nextProfiles, activeProfileId: nextActiveId },
    { deletedProfileId: profileId }
  );
};

export const loadFyugpRulesConfig = () => {
  const store = loadUniversityProfilesStore();
  return store.profiles.find((p) => p.id === store.activeProfileId) || store.profiles[0];
};

export const getActiveFyugpRulesConfig = () => {
  if (memoryCachedStore) {
    return (
      memoryCachedStore.profiles.find((p) => p.id === memoryCachedStore.activeProfileId) ||
      memoryCachedStore.profiles[0]
    );
  }
  return loadFyugpRulesConfig();
};

export const saveFyugpRulesConfig = (config) => {
  const store = upsertUniversityProfile(config, { makeActive: true });
  return store.profiles.find((p) => p.id === store.activeProfileId) || store.profiles[0];
};

export const resetFyugpRulesConfig = () => {
  const defaultStore = createDefaultProfilesStore();
  memoryCachedStore = defaultStore;
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.removeItem(FYUGP_PROFILES_STORAGE_KEY);
      window.localStorage.removeItem(FYUGP_RULES_STORAGE_KEY);
    }
  } catch {
    // Ignore storage errors
  }
  dispatchRulesUpdated({ reset: true, activeProfileId: defaultStore.activeProfileId });
  return defaultStore.profiles[0];
};
