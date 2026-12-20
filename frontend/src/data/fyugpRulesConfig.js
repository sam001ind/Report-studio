/**
 * Configurable Academic Stream & Audit Rules Store (FYUGP / FYIMP / SLL / Custom Streams)
 *
 * Stores ONLY non-PII rule configuration in localStorage (mirrored in memory for fast reads
 * across 1M+ student course rows) and broadcasts a live event whenever rules are updated.
 */

export const FYUGP_RULES_STORAGE_KEY = 'opsgrid_fyugp_rules_config_v1';
export const FYUGP_RULES_UPDATED_EVENT = 'opsgrid:fyugp-rules-updated';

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

export const DEFAULT_BASE_RULES = {
  EXIT_3YR_MIN_CREDITS: 133,
  EXIT_3YR_MAX_CREDITS: 180,
  EXIT_4YR_MIN_CREDITS: 177,
  EXIT_4YR_SEM78_CREDITS: 44,
  EXIT_4YR_MAX_CREDITS: 240,
  MAX_YEARS_DURATION: 8,
  FAST_TRACK_SEMESTERS: 7,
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
  KKS_REQUIRED: true,
  DISCIPLINE_3YR_MIN_CREDITS: 92,
  MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP: 94,
  MAJOR_MIN_CREDITS: 68,
  MAJOR_LEVEL_300_PLUS_MIN_COURSES: 10,
  SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS: 24,
  MINOR_MIN_CREDITS: 24,
  MULTI_DISC_EACH_MINOR_CREDITS: 12,
  DOUBLE_MAJOR_B_MIN_CREDITS: 54,
  DOUBLE_MAJOR_B_HONOURS_BRIDGE_CREDITS: 14,
  IN_PROGRESS_DOUBLE_MAJOR_MIN_B: 36,
  IN_PROGRESS_DOUBLE_MAJOR_RATIO_MIN_B: 28,
  IN_PROGRESS_DOUBLE_MAJOR_RATIO: 0.7,
  IN_PROGRESS_MULTI_DISC_MIN_EACH_MINOR: 12,
  IN_PROGRESS_MINOR_MIN_B: 12,
  IN_PROGRESS_BALANCED_MULTIDISC_MAX_GAP: 8,
  RESEARCH_MIN_PERCENT: 75,
  RESEARCH_MIN_CGPA: 7.5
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

export const cloneBaseRules = (rules = DEFAULT_BASE_RULES) => ({
  ...DEFAULT_BASE_RULES,
  ...(rules || {}),
  FOUNDATION_BREAKDOWN: {
    ...DEFAULT_BASE_RULES.FOUNDATION_BREAKDOWN,
    ...(rules?.FOUNDATION_BREAKDOWN || {})
  }
});

export const DEFAULT_FYUGP_RULES_CONFIG = {
  version: 1,
  streams: DEFAULT_STREAMS.map((s) => ({ ...s, keywords: [...s.keywords] })),
  baseRules: cloneBaseRules(DEFAULT_BASE_RULES),
  streamOverrides: {},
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
  FAST_TRACK_SEMESTERS: [1, 16],
  FOUNDATION_COURSE_CREDITS: [0.5, 20],
  DISCIPLINE_COURSE_CREDITS: [0.5, 20],
  FOUNDATION_TOTAL_CREDITS: [0, 300],
  INTERNSHIP_CREDITS: [0, 40],
  INTERNSHIP_MAX_MARKS: [1, 500],
  DISCIPLINE_3YR_MIN_CREDITS: [0, 400],
  MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP: [0, 400],
  MAJOR_MIN_CREDITS: [0, 400],
  MAJOR_LEVEL_300_PLUS_MIN_COURSES: [0, 50],
  SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS: [0, 200],
  MINOR_MIN_CREDITS: [0, 200],
  MULTI_DISC_EACH_MINOR_CREDITS: [0, 200],
  DOUBLE_MAJOR_B_MIN_CREDITS: [0, 300],
  DOUBLE_MAJOR_B_HONOURS_BRIDGE_CREDITS: [0, 100],
  IN_PROGRESS_DOUBLE_MAJOR_MIN_B: [0, 200],
  IN_PROGRESS_DOUBLE_MAJOR_RATIO_MIN_B: [0, 200],
  IN_PROGRESS_DOUBLE_MAJOR_RATIO: [0, 1],
  IN_PROGRESS_MULTI_DISC_MIN_EACH_MINOR: [0, 200],
  IN_PROGRESS_MINOR_MIN_B: [0, 200],
  IN_PROGRESS_BALANCED_MULTIDISC_MAX_GAP: [0, 100],
  RESEARCH_MIN_PERCENT: [0, 100],
  RESEARCH_MIN_CGPA: [0, 10]
};

const sanitizeStreamId = (val = '') =>
  String(val || '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9_-]/g, '')
    .slice(0, 20);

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

const sanitizeRulePatch = (rawPatch, baseDefaults = DEFAULT_BASE_RULES) => {
  if (!rawPatch || typeof rawPatch !== 'object' || Array.isArray(rawPatch)) return {};
  const out = {};

  for (const [key, bounds] of Object.entries(NUMERIC_RULE_LIMITS)) {
    if (rawPatch[key] === undefined || rawPatch[key] === null || rawPatch[key] === '') continue;
    const num = Number(rawPatch[key]);
    if (!Number.isFinite(num)) continue;
    const clamped = Math.min(bounds[1], Math.max(bounds[0], num));
    out[key] = clamped;
  }

  for (const boolKey of ['INTERNSHIP_REQUIRED', 'KKS_REQUIRED']) {
    if (typeof rawPatch[boolKey] === 'boolean') {
      out[boolKey] = rawPatch[boolKey];
    }
  }

  if (rawPatch.FOUNDATION_BREAKDOWN && typeof rawPatch.FOUNDATION_BREAKDOWN === 'object') {
    const fbOut = {};
    for (const cat of ['AEC', 'MDC', 'VAC', 'SEC']) {
      const v = rawPatch.FOUNDATION_BREAKDOWN[cat];
      if (v === undefined || v === null || v === '') continue;
      const num = Number(v);
      if (Number.isFinite(num)) {
        fbOut[cat] = Math.min(100, Math.max(0, num));
      }
    }
    if (Object.keys(fbOut).length > 0) {
      out.FOUNDATION_BREAKDOWN = fbOut;
    }
  }

  if (out === undefined) return baseDefaults;
  return out;
};

export const sanitizeFyugpRulesConfig = (raw = null) => {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    return {
      version: 1,
      streams: DEFAULT_STREAMS.map((s) => ({ ...s, keywords: [...s.keywords] })),
      baseRules: cloneBaseRules(DEFAULT_BASE_RULES),
      streamOverrides: {},
      kks: {
        semesterNumber: DEFAULT_KKS_CONFIG.semesterNumber,
        languageSubjectCodes: [...DEFAULT_KKS_CONFIG.languageSubjectCodes],
        explicitCourseCodes: [...DEFAULT_KKS_CONFIG.explicitCourseCodes],
        titleKeywords: [...DEFAULT_KKS_CONFIG.titleKeywords]
      }
    };
  }

  // 1. Streams
  const seenIds = new Set();
  const rawStreams = Array.isArray(raw.streams) ? raw.streams : DEFAULT_STREAMS;
  const streams = [];
  for (let i = 0; i < rawStreams.length; i++) {
    const item = rawStreams[i];
    if (!item || typeof item !== 'object') continue;
    const id = sanitizeStreamId(item.id);
    if (!id || id.length < 2 || seenIds.has(id)) continue;
    seenIds.add(id);
    const keywords = sanitizeKeywordList(item.keywords, { upper: true });
    if (keywords.length === 0) keywords.push(id);
    const color = STREAM_COLOR_PALETTES[item.color] ? item.color : 'slate';
    streams.push({
      id,
      label: String(item.label || id).trim().slice(0, 60) || id,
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

  // 2. Base rules
  const basePatch = sanitizeRulePatch(raw.baseRules);
  const baseRules = {
    ...cloneBaseRules(DEFAULT_BASE_RULES),
    ...basePatch,
    FOUNDATION_BREAKDOWN: {
      ...DEFAULT_BASE_RULES.FOUNDATION_BREAKDOWN,
      ...(basePatch.FOUNDATION_BREAKDOWN || {})
    }
  };

  // 3. Per-stream overrides (only keep valid partial patches)
  const streamOverrides = {};
  if (raw.streamOverrides && typeof raw.streamOverrides === 'object' && !Array.isArray(raw.streamOverrides)) {
    for (const [rawId, rawOverride] of Object.entries(raw.streamOverrides)) {
      const id = sanitizeStreamId(rawId);
      if (!id) continue;
      const patch = sanitizeRulePatch(rawOverride);
      if (Object.keys(patch).length > 0) {
        streamOverrides[id] = patch;
      }
    }
  }

  // 4. KKS rules
  const rawKks = raw.kks && typeof raw.kks === 'object' ? raw.kks : {};
  const semNum = Number(rawKks.semesterNumber);
  const kks = {
    semesterNumber: Number.isFinite(semNum) && semNum >= 0 && semNum <= 8
      ? Math.round(semNum)
      : DEFAULT_KKS_CONFIG.semesterNumber,
    languageSubjectCodes: Array.isArray(rawKks.languageSubjectCodes) || typeof rawKks.languageSubjectCodes === 'string'
      ? sanitizeKeywordList(rawKks.languageSubjectCodes, { upper: true }).map((c) => c.replace(/[^A-Z0-9]/g, '')).filter(Boolean)
      : [...DEFAULT_KKS_CONFIG.languageSubjectCodes],
    explicitCourseCodes: Array.isArray(rawKks.explicitCourseCodes) || typeof rawKks.explicitCourseCodes === 'string'
      ? sanitizeKeywordList(rawKks.explicitCourseCodes, { upper: true }).map((c) => c.replace(/[^A-Z0-9]/g, '')).filter(Boolean)
      : [...DEFAULT_KKS_CONFIG.explicitCourseCodes],
    titleKeywords: Array.isArray(rawKks.titleKeywords) || typeof rawKks.titleKeywords === 'string'
      ? sanitizeKeywordList(rawKks.titleKeywords, { upper: false })
      : [...DEFAULT_KKS_CONFIG.titleKeywords]
  };

  return {
    version: 1,
    streams,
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
  if (!override || typeof override !== 'object') {
    return base;
  }
  return {
    ...base,
    ...override,
    FOUNDATION_BREAKDOWN: {
      ...base.FOUNDATION_BREAKDOWN,
      ...(override.FOUNDATION_BREAKDOWN || {})
    }
  };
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

let memoryCachedConfig = null;

export const loadFyugpRulesConfig = () => {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      const raw = window.localStorage.getItem(FYUGP_RULES_STORAGE_KEY);
      if (raw) {
        const clean = sanitizeFyugpRulesConfig(JSON.parse(raw));
        memoryCachedConfig = clean;
        return clean;
      }
    }
  } catch {
    // Fallback to defaults
  }
  const defaults = sanitizeFyugpRulesConfig(DEFAULT_FYUGP_RULES_CONFIG);
  memoryCachedConfig = defaults;
  return defaults;
};

export const getActiveFyugpRulesConfig = () => {
  if (memoryCachedConfig) return memoryCachedConfig;
  return loadFyugpRulesConfig();
};

export const saveFyugpRulesConfig = (config) => {
  const clean = sanitizeFyugpRulesConfig(config);
  memoryCachedConfig = clean;
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(FYUGP_RULES_STORAGE_KEY, JSON.stringify(clean));
    }
    if (typeof window !== 'undefined' && typeof window.dispatchEvent === 'function') {
      window.dispatchEvent(new CustomEvent(FYUGP_RULES_UPDATED_EVENT, { detail: { version: clean.version } }));
    }
  } catch {
    // Ignore storage errors
  }
  return clean;
};

export const resetFyugpRulesConfig = () => {
  const defaults = sanitizeFyugpRulesConfig(DEFAULT_FYUGP_RULES_CONFIG);
  memoryCachedConfig = defaults;
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.removeItem(FYUGP_RULES_STORAGE_KEY);
    }
    if (typeof window !== 'undefined' && typeof window.dispatchEvent === 'function') {
      window.dispatchEvent(new CustomEvent(FYUGP_RULES_UPDATED_EVENT, { detail: { reset: true } }));
    }
  } catch {
    // Ignore storage errors
  }
  return defaults;
};
