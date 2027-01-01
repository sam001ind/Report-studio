import { useState, useRef } from 'react';
import {
  Save,
  RotateCcw,
  Download,
  Upload,
  Plus,
  Trash2,
  ArrowUp,
  ArrowDown,
  CheckCircle2,
  AlertCircle,
  X,
  SlidersHorizontal,
  Tag,
  GraduationCap,
  GitBranch,
  Layers,
  ShieldAlert,
  ShieldCheck,
  Building2,
  Copy,
  CalendarDays
} from 'lucide-react';
import {
  DEFAULT_BASE_RULES,
  DEFAULT_COURSE_CLASSIFICATION,
  DEFAULT_PATHWAY_CONFIG,
  KANNUR_FYUGP_SEMESTER_PAPER_COUNTS,
  PATHWAY_KEYS,
  SEMESTER_PAPER_EXCEPTION_SITUATIONS,
  SEMESTER_PAPER_RULE_SEMESTERS,
  STREAM_COLOR_PALETTES,
  cloneUniversityProfile,
  createUniversityProfile,
  deleteUniversityProfile,
  exportCleanUniversityProfileJson,
  hasSemesterPaperExceptionCondition,
  loadUniversityProfilesStore,
  parsePaperCountRule,
  resetFyugpRulesConfig,
  sanitizeFyugpRulesConfig,
  saveFyugpRulesConfig,
  setActiveUniversityProfile,
  upsertUniversityProfile
} from '../data/fyugpRulesConfig';
import { loadSubjectIdentifications, buildSubjectCodeMap } from '../data/subjectIdentificationData';
import {
  classifyFyugpCourse,
  detectProgrammeStream,
  evaluateStudentCourseRestrictions,
  resolveKannurSubjectName
} from '../utils/fyugpAuditHelpers';

const editorStyles = {
  container: {
    display: 'flex',
    flexDirection: 'column',
    gap: '14px',
    color: 'var(--ink)',
    fontFamily: 'var(--font-family, Inter, sans-serif)'
  },
  btn: {
    backgroundColor: 'var(--panel)',
    color: 'var(--ink)',
    border: '1px solid var(--line)',
    padding: '7px 12px',
    borderRadius: '8px',
    cursor: 'pointer',
    fontSize: '12px',
    fontWeight: 600,
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px'
  },
  primaryBtn: {
    backgroundColor: 'var(--accent)',
    color: '#ffffff',
    border: '1px solid var(--accent)',
    padding: '7px 14px',
    borderRadius: '8px',
    cursor: 'pointer',
    fontSize: '12px',
    fontWeight: 700,
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px'
  },
  dangerBtn: {
    backgroundColor: '#dc2626',
    color: '#ffffff',
    border: '1px solid #dc2626',
    padding: '7px 12px',
    borderRadius: '8px',
    cursor: 'pointer',
    fontSize: '12px',
    fontWeight: 700,
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px'
  },
  input: {
    width: '100%',
    padding: '7px 10px',
    borderRadius: '8px',
    border: '1px solid var(--line)',
    backgroundColor: 'var(--bg)',
    color: 'var(--ink)',
    fontSize: '12.5px',
    boxSizing: 'border-box'
  },
  card: {
    border: '1px solid var(--line)',
    borderRadius: '12px',
    padding: '14px',
    backgroundColor: 'var(--panel)'
  },
  sectionTitle: {
    margin: '0 0 10px 0',
    fontSize: '13px',
    fontWeight: 800,
    color: 'var(--ink)'
  },
  fieldGrid: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fill, minmax(205px, 1fr))',
    gap: '10px'
  },
  fieldLabel: {
    display: 'block',
    fontSize: '11px',
    fontWeight: 700,
    color: 'var(--muted)',
    marginBottom: '4px'
  },
  label: {
    display: 'block',
    fontSize: '11px',
    fontWeight: 700,
    color: 'var(--muted)',
    marginBottom: '4px'
  }
};

const formatSubjectTokenLabel = (rawTok, subjectCodeMap) =>
  String(rawTok || '')
    .split('/')
    .map((part) => part.trim().toUpperCase())
    .filter(Boolean)
    .map((code) => {
      const name = resolveKannurSubjectName(code, subjectCodeMap);
      return name && name !== code ? `${code} · ${name}` : code;
    })
    .join(' / ');

const computeMutualPairList = (members = []) => {
  const clean = members.filter(Boolean);
  const pairs = [];
  for (let a = 0; a < clean.length; a++) {
    for (let b = a + 1; b < clean.length; b++) {
      pairs.push(`${clean[a]} ↔ ${clean[b]}`);
    }
  }
  return pairs;
};

const computePairRulePreview = (progCodes = [], restrictedCodes = [], bidirectional = true) => {
  const aList = progCodes.filter(Boolean);
  const bList = restrictedCodes.filter(Boolean);
  if (aList.length === 0 || bList.length === 0) return [];
  const out = [];
  for (const a of aList) {
    for (const b of bList) {
      out.push(`${a} ${bidirectional ? '↔' : '→'} ${b}`);
    }
  }
  return out;
};

const sanitizeSubjectToken = (raw = '', allowAliases = false) => {
  const cleaned = String(raw || '').trim().toUpperCase();
  if (!cleaned) return '';
  if (allowAliases) {
    return cleaned
      .split('/')
      .map((p) => p.replace(/[^A-Z0-9]/g, '').slice(0, 12))
      .filter(Boolean)
      .join('/');
  }
  return cleaned.replace(/[^A-Z0-9]/g, '').slice(0, 12);
};

const SubjectTagPicker = ({
  label,
  helperText,
  codes = [],
  onChange,
  subjectDirectory = [],
  subjectCodeMap = {},
  allowAliases = false,
  tone = 'accent',
  placeholder = 'Type code(s), e.g. FNG, HIN'
}) => {
  const [draftInput, setDraftInput] = useState('');
  const palette =
    tone === 'rose'
      ? { bg: 'var(--rose-soft)', border: 'rgba(225, 29, 72, 0.35)', text: 'var(--rose-ink)' }
      : tone === 'teal'
        ? { bg: 'var(--teal-soft)', border: 'rgba(13, 148, 136, 0.35)', text: 'var(--teal-ink)' }
        : { bg: 'var(--accent-soft)', border: 'rgba(13, 110, 138, 0.35)', text: 'var(--accent-glow, var(--accent))' };

  const cleanCodes = Array.isArray(codes) ? codes.filter(Boolean) : [];

  const commitTokens = (rawText) => {
    const incoming = String(rawText || '')
      .split(/[\n,;]+/)
      .map((tok) => sanitizeSubjectToken(tok, allowAliases))
      .filter(Boolean);
    if (incoming.length === 0) return;
    const next = [...cleanCodes];
    for (const tok of incoming) {
      if (!next.includes(tok)) next.push(tok);
    }
    onChange(next);
    setDraftInput('');
  };

  const addSingleCode = (code) => {
    const tok = sanitizeSubjectToken(code, allowAliases);
    if (!tok) return;
    if (!cleanCodes.includes(tok)) onChange([...cleanCodes, tok]);
  };

  const removeCode = (tok) => {
    onChange(cleanCodes.filter((c) => c !== tok));
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px' }}>
        <span style={{ ...editorStyles.fieldLabel, marginBottom: 0 }}>{label}</span>
        {cleanCodes.length > 0 && (
          <button
            type="button"
            onClick={() => onChange([])}
            style={{
              background: 'none',
              border: 'none',
              color: 'var(--muted)',
              fontSize: '10.5px',
              fontWeight: 600,
              cursor: 'pointer',
              padding: '0 2px',
              boxShadow: 'none'
            }}
          >
            Clear ({cleanCodes.length})
          </button>
        )}
      </div>

      {/* Selected Pills */}
      <div
        style={{
          minHeight: '36px',
          padding: '6px 8px',
          borderRadius: '8px',
          border: '1px solid var(--line)',
          backgroundColor: 'var(--panel)',
          display: 'flex',
          flexWrap: 'wrap',
          gap: '5px',
          alignItems: 'center'
        }}
      >
        {cleanCodes.length === 0 ? (
          <span style={{ fontSize: '11.5px', color: 'var(--muted)', fontStyle: 'italic' }}>
            None added yet — pick from dropdown or type below
          </span>
        ) : (
          cleanCodes.map((tok) => (
            <span
              key={tok}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '5px',
                padding: '3px 8px',
                borderRadius: '999px',
                backgroundColor: palette.bg,
                border: `1px solid ${palette.border}`,
                color: palette.text,
                fontSize: '11px',
                fontWeight: 700,
                lineHeight: 1.25
              }}
            >
              <span>{formatSubjectTokenLabel(tok, subjectCodeMap)}</span>
              <button
                type="button"
                onClick={() => removeCode(tok)}
                aria-label={`Remove ${tok}`}
                title={`Remove ${tok}`}
                style={{
                  background: 'transparent',
                  border: 'none',
                  color: 'inherit',
                  padding: 0,
                  cursor: 'pointer',
                  display: 'inline-flex',
                  alignItems: 'center',
                  opacity: 0.75,
                  boxShadow: 'none'
                }}
              >
                <X size={12} />
              </button>
            </span>
          ))
        )}
      </div>

      {/* Pick from Master + Type & Add */}
      <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
        {subjectDirectory.length > 0 && (
          <select
            value=""
            onChange={(e) => {
              if (e.target.value) addSingleCode(e.target.value);
            }}
            style={{ ...editorStyles.input, flex: '1 1 175px', minWidth: '150px', backgroundColor: 'var(--panel)' }}
            aria-label={`Pick subject for ${label}`}
          >
            <option value="">+ Pick from Subject Master...</option>
            {subjectDirectory.map((s) => (
              <option key={s.code} value={s.code}>
                {s.code} — {s.name}
              </option>
            ))}
          </select>
        )}
        <div style={{ display: 'flex', gap: '5px', flex: '1 1 175px', minWidth: '150px' }}>
          <input
            type="text"
            value={draftInput}
            onChange={(e) => setDraftInput(e.target.value.toUpperCase())}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ',') {
                e.preventDefault();
                commitTokens(draftInput);
              }
            }}
            placeholder={placeholder}
            style={{ ...editorStyles.input, flex: 1, backgroundColor: 'var(--panel)' }}
            aria-label={`Type subject code for ${label}`}
          />
          <button
            type="button"
            style={{
              ...editorStyles.btn,
              padding: '6px 10px',
              whiteSpace: 'nowrap',
              opacity: draftInput.trim() ? 1 : 0.6
            }}
            onClick={() => commitTokens(draftInput)}
          >
            <Plus size={12} /> Add
          </button>
        </div>
      </div>

      {helperText && (
        <div style={{ fontSize: '10.5px', color: 'var(--muted)', lineHeight: 1.35 }}>
          {helperText}
        </div>
      )}
    </div>
  );
};

const TogglePill = ({ active, label, onClick, tone = 'accent' }) => {
  const activeStyle =
    tone === 'rose'
      ? { bg: '#e11d48', border: '#e11d48', color: '#ffffff' }
      : tone === 'amber'
        ? { bg: '#d97706', border: '#d97706', color: '#ffffff' }
        : { bg: 'var(--accent)', border: 'var(--accent)', color: '#ffffff' };

  return (
    <button
      type="button"
      onClick={onClick}
      style={{
        padding: '4px 10px',
        borderRadius: '999px',
        fontSize: '11px',
        fontWeight: 700,
        cursor: 'pointer',
        border: `1px solid ${active ? activeStyle.border : 'var(--line)'}`,
        backgroundColor: active ? activeStyle.bg : 'var(--panel)',
        color: active ? activeStyle.color : 'var(--muted)',
        boxShadow: 'none',
        display: 'inline-flex',
        alignItems: 'center',
        gap: '4px'
      }}
    >
      {active && <CheckCircle2 size={11} />}
      <span>{label}</span>
    </button>
  );
};

const TABS = [
  { key: 'streams', label: 'Streams', icon: Tag },
  { key: 'categories', label: 'Course Categories & Codes', icon: Layers },
  { key: 'mandatory', label: 'Mandatory Courses', icon: ShieldCheck },
  { key: 'semesterPapers', label: 'Semester Paper Rules', icon: CalendarDays },
  { key: 'restrictions', label: 'Course Restrictions', icon: ShieldAlert },
  { key: 'credits', label: 'Credits, Exits & Gates', icon: GraduationCap },
  { key: 'pathways', label: 'Pathways', icon: GitBranch }
];

// Kannur exempts eligible differently abled students from the second language. The order predates FYUGP;
// 1 AEC in Semesters 1-2 with the credits waived follows the setting chosen for this app.
// The name is neutral because it is printed in Excel reports.
const KANNUR_LANGUAGE_EXEMPTION = {
  id: 'second_language_exemption',
  name: 'Second language exemption',
  situation: 'prn_list',
  applyToStreams: ['FYUGP'],
  applyToSemesters: [1, 2],
  effect: 'counts',
  counts: { AEC: '1' },
  waiveCredits: true,
  waiveDegreeTotal: true,
  clauseLabel: 'U.O. No. Acad/D3/5239/2007 dated 09/04/2010'
};

const splitCsvList = (text = '', { upper = false } = {}) =>
  String(text || '')
    .split(/[\n,;]+/)
    .map((s) => (upper ? s.trim().toUpperCase() : s.trim()))
    .filter(Boolean);

const makeSlug = (val = '') =>
  String(val || '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 36);

const getActiveProfileFromStore = (store) =>
  store.profiles.find((p) => p.id === store.activeProfileId) || store.profiles[0];

const FyugpRulesEditor = ({ onSaved, onClose }) => {
  const importInputRef = useRef(null);
  const [profilesStore, setProfilesStore] = useState(() => loadUniversityProfilesStore());
  const [draft, setDraft] = useState(() => getActiveProfileFromStore(loadUniversityProfilesStore()));
  const [activeTab, setActiveTab] = useState('streams');
  const [ruleScope, setRuleScope] = useState('BASE'); // 'BASE' or stream.id
  const [isDirty, setIsDirty] = useState(false);
  const [status, setStatus] = useState(null);
  const [confirmReset, setConfirmReset] = useState(false);
  const [confirmDeleteProfile, setConfirmDeleteProfile] = useState(false);

  // New University Profile inline panel state
  const [showNewProfile, setShowNewProfile] = useState(false);
  const [newUnivName, setNewUnivName] = useState('');
  const [newSchemeName, setNewSchemeName] = useState('NEP 2020 / UG Regulations');
  const [newUnivTemplate, setNewUnivTemplate] = useState('generic_nep');

  // Add new stream form state
  const [newStreamId, setNewStreamId] = useState('');
  const [newStreamLabel, setNewStreamLabel] = useState('');
  const [newStreamKeywords, setNewStreamKeywords] = useState('');
  const [newStreamColor, setNewStreamColor] = useState('emerald');

  // Add new foundation category state
  const [newCatCode, setNewCatCode] = useState('');
  const [newCatLabel, setNewCatLabel] = useState('');
  const [newCatMinCredits, setNewCatMinCredits] = useState('6');
  const [newCatCourseCredits, setNewCatCourseCredits] = useState('');
  const [newCatAliases, setNewCatAliases] = useState('');

  // Add new mandatory rule state
  const [newMandName, setNewMandName] = useState('');
  const [newMandCats, setNewMandCats] = useState(['VAC']);
  const [newMandAnyCat, setNewMandAnyCat] = useState(false);
  const [newMandExit, setNewMandExit] = useState('exit3Yr');
  const [newMandKeywords, setNewMandKeywords] = useState('');
  const [newMandClause, setNewMandClause] = useState('');

  // Add new custom university pathway state
  const [newCustomPwLabel, setNewCustomPwLabel] = useState('');

  // Add new programme-course restriction rule state
  const [newRestrName, setNewRestrName] = useState('');
  const [newRestrMode, setNewRestrMode] = useState('pair'); // 'pair' | 'mutual_group'
  const [newRestrProgCodes, setNewRestrProgCodes] = useState([]);
  const [newRestrCourseCodes, setNewRestrCourseCodes] = useState([]);
  const [newRestrGroupMembers, setNewRestrGroupMembers] = useState([]);
  const [newRestrCategories, setNewRestrCategories] = useState([]);
  const [newRestrExcludeCategories, setNewRestrExcludeCategories] = useState(['AEC']);
  const [newRestrApplyStreams, setNewRestrApplyStreams] = useState([]);
  const [newRestrApplySemesters, setNewRestrApplySemesters] = useState([]);
  const [newRestrBlocksExit, setNewRestrBlocksExit] = useState(false);
  const [newRestrBidirectional, setNewRestrBidirectional] = useState(true);
  const [newRestrClause, setNewRestrClause] = useState('');
  const [newRestrNote, setNewRestrNote] = useState('');
  const [newRestrFeedback, setNewRestrFeedback] = useState(null); // { type: 'error' | 'success', text }

  // Subject Master Directory (user-maintained, zero hardcoded lists)
  const [subjectDirectory] = useState(() => {
    const list = loadSubjectIdentifications();
    return Array.isArray(list) ? list : [];
  });
  const subjectCodeMap = buildSubjectCodeMap(subjectDirectory);

  // Live stream tester
  const [testTerm, setTestTerm] = useState(
    'Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2024-Botany-BSc Year I SEMESTER I'
  );
  // Live course code parser tester (Tab 2)
  const [testCourseCode, setTestCourseCode] = useState('KU1DSCBOT101');
  const [testCourseTitle, setTestCourseTitle] = useState('');
  // Live restriction rule tester (Tab 4)
  const [testRestrProgCode, setTestRestrProgCode] = useState('');
  const [testRestrCourseCode, setTestRestrCourseCode] = useState('');
  const [testRestrStream, setTestRestrStream] = useState('');

  const foundationCategories =
    draft.courseClassification?.foundationCategories || DEFAULT_COURSE_CLASSIFICATION.foundationCategories;
  const disciplineCategories =
    draft.courseClassification?.disciplineCategories || DEFAULT_COURSE_CLASSIFICATION.disciplineCategories;
  const allSelectableCategories = Array.from(
    new Set([...foundationCategories.map((c) => c.code), ...disciplineCategories])
  );
  const mandatoryCourses = Array.isArray(draft.mandatoryCourses) ? draft.mandatoryCourses : [];
  const courseRestrictionRules = Array.isArray(draft.courseRestrictionRules) ? draft.courseRestrictionRules : [];
  const pathwayConfig = draft.pathwayConfig || DEFAULT_PATHWAY_CONFIG;
  const customPathways = Array.isArray(draft.customPathways) ? draft.customPathways : [];

  const semesterPaperRules = draft.semesterPaperRules || {};
  const semesterPaperBase = semesterPaperRules.base || {};
  const semesterPaperGrids = [
    { scope: 'BASE', grid: semesterPaperBase },
    ...Object.entries(semesterPaperRules.streams || {}).map(([scope, grid]) => ({ scope, grid }))
  ];
  const semesterPaperSetCount = SEMESTER_PAPER_RULE_SEMESTERS.filter((sem) =>
    semesterPaperGrids.some(({ grid }) => Object.keys(grid[sem] || {}).length > 0)
  ).length;

  const updateDraft = (updater) => {
    setDraft((prev) => (typeof updater === 'function' ? updater(prev) : updater));
    setIsDirty(true);
    setStatus(null);
    setConfirmReset(false);
  };

  // Profile management actions
  const handleSwitchProfile = (profileId) => {
    const nextStore = setActiveUniversityProfile(profileId);
    setProfilesStore(nextStore);
    setDraft(getActiveProfileFromStore(nextStore));
    setRuleScope('BASE');
    setIsDirty(false);
    setConfirmDeleteProfile(false);
    const active = getActiveProfileFromStore(nextStore);
    setStatus({ type: 'success', text: `Switched active university profile to "${active.universityName}".` });
    if (typeof onSaved === 'function') onSaved(active);
  };

  const handleCreateProfile = () => {
    const cleanName = newUnivName.trim();
    if (!cleanName) {
      setStatus({ type: 'error', text: 'Enter a University / Institution name first.' });
      return;
    }
    const created = createUniversityProfile(cleanName, {
      schemeName: newSchemeName.trim() || 'UG Regulations',
      template: newUnivTemplate,
      baseProfile: draft
    });
    const nextStore = upsertUniversityProfile(created, { makeActive: true });
    setProfilesStore(nextStore);
    setDraft(getActiveProfileFromStore(nextStore));
    setRuleScope('BASE');
    setIsDirty(false);
    setShowNewProfile(false);
    setNewUnivName('');
    setStatus({ type: 'success', text: `Created and activated "${created.universityName}" (${created.schemeName}).` });
    if (typeof onSaved === 'function') onSaved(created);
  };

  const handleCloneActiveProfile = () => {
    const cloned = cloneUniversityProfile(draft, `${draft.universityName} (Copy)`, draft.schemeName);
    const nextStore = upsertUniversityProfile(cloned, { makeActive: true });
    setProfilesStore(nextStore);
    setDraft(getActiveProfileFromStore(nextStore));
    setRuleScope('BASE');
    setIsDirty(false);
    setStatus({ type: 'success', text: `Cloned profile as "${cloned.universityName}".` });
    if (typeof onSaved === 'function') onSaved(cloned);
  };

  const handleDeleteActiveProfile = () => {
    if (profilesStore.profiles.length <= 1) return;
    const removedName = draft.universityName;
    const nextStore = deleteUniversityProfile(draft.id);
    setProfilesStore(nextStore);
    const nextActive = getActiveProfileFromStore(nextStore);
    setDraft(nextActive);
    setRuleScope('BASE');
    setIsDirty(false);
    setConfirmDeleteProfile(false);
    setStatus({ type: 'success', text: `Deleted profile "${removedName}". Now using "${nextActive.universityName}".` });
    if (typeof onSaved === 'function') onSaved(nextActive);
  };

  // Helper to read effective value for the active ruleScope ('BASE' or stream override)
  const isStreamScope = ruleScope !== 'BASE';
  const currentOverride = isStreamScope ? draft.streamOverrides?.[ruleScope] || {} : {};
  const hasStreamPaperCounts = (streamId) =>
    Object.values(draft.semesterPaperRules?.streams?.[streamId] || {}).some((row) => Object.keys(row).length > 0);
  const hasStreamOverride =
    isStreamScope && (Object.keys(currentOverride).length > 0 || hasStreamPaperCounts(ruleScope));

  const getRuleValue = (key) => {
    if (isStreamScope && currentOverride[key] !== undefined) {
      return currentOverride[key];
    }
    return draft.baseRules?.[key] ?? DEFAULT_BASE_RULES[key];
  };

  const getFoundationValue = (catCode) => {
    if (isStreamScope && currentOverride.FOUNDATION_BREAKDOWN?.[catCode] !== undefined) {
      return currentOverride.FOUNDATION_BREAKDOWN[catCode];
    }
    if (draft.baseRules?.FOUNDATION_BREAKDOWN?.[catCode] !== undefined) {
      return draft.baseRules.FOUNDATION_BREAKDOWN[catCode];
    }
    const cat = foundationCategories.find((c) => c.code === catCode);
    return cat ? cat.minCredits : 0;
  };

  const isRuleOverridden = (key) => isStreamScope && currentOverride[key] !== undefined;
  const isFoundationOverridden = (catCode) =>
    isStreamScope && currentOverride.FOUNDATION_BREAKDOWN?.[catCode] !== undefined;

  const setRuleValue = (key, rawValue, { isBoolean = false, isText = false } = {}) => {
    const val = isBoolean
      ? Boolean(rawValue)
      : isText
        ? String(rawValue ?? '')
        : rawValue === ''
          ? ''
          : Number(rawValue);
    updateDraft((prev) => {
      if (!isStreamScope) {
        const nextCc =
          key === 'INTERNSHIP_DUE_BY_SEMESTER'
            ? {
                ...prev.courseClassification,
                internship: {
                  ...prev.courseClassification?.internship,
                  dueBySemester: val === '' ? 0 : Math.max(0, Math.round(Number(val) || 0))
                }
              }
            : prev.courseClassification;
        return {
          ...prev,
          courseClassification: nextCc,
          baseRules: {
            ...prev.baseRules,
            [key]: val
          }
        };
      }
      const prevOverrides = prev.streamOverrides || {};
      const nextStreamOverride = { ...(prevOverrides[ruleScope] || {}) };
      if (val === '' || val === undefined) {
        delete nextStreamOverride[key];
      } else {
        nextStreamOverride[key] = val;
      }
      const nextOverrides = { ...prevOverrides };
      if (Object.keys(nextStreamOverride).length === 0) {
        delete nextOverrides[ruleScope];
      } else {
        nextOverrides[ruleScope] = nextStreamOverride;
      }
      return { ...prev, streamOverrides: nextOverrides };
    });
  };

  const setFoundationValue = (catCode, rawValue) => {
    const val = rawValue === '' ? '' : Number(rawValue);
    updateDraft((prev) => {
      if (!isStreamScope) {
        const nextCats = (prev.courseClassification?.foundationCategories || []).map((c) =>
          c.code === catCode ? { ...c, minCredits: val === '' ? 0 : val } : c
        );
        return {
          ...prev,
          courseClassification: {
            ...prev.courseClassification,
            foundationCategories: nextCats
          },
          baseRules: {
            ...prev.baseRules,
            FOUNDATION_BREAKDOWN: {
              ...prev.baseRules.FOUNDATION_BREAKDOWN,
              [catCode]: val
            }
          }
        };
      }
      const prevOverrides = prev.streamOverrides || {};
      const prevStream = prevOverrides[ruleScope] || {};
      const nextFb = { ...(prevStream.FOUNDATION_BREAKDOWN || {}) };
      if (val === '' || val === undefined) {
        delete nextFb[catCode];
      } else {
        nextFb[catCode] = val;
      }
      const nextStream = { ...prevStream };
      if (Object.keys(nextFb).length === 0) {
        delete nextStream.FOUNDATION_BREAKDOWN;
      } else {
        nextStream.FOUNDATION_BREAKDOWN = nextFb;
      }
      const nextOverrides = { ...prevOverrides };
      if (Object.keys(nextStream).length === 0) {
        delete nextOverrides[ruleScope];
      } else {
        nextOverrides[ruleScope] = nextStream;
      }
      return { ...prev, streamOverrides: nextOverrides };
    });
  };

  const updateSemesterPaperOption = (key, value) => {
    updateDraft((prev) => ({ ...prev, semesterPaperRules: { ...prev.semesterPaperRules, [key]: value } }));
  };

  const semesterPaperExceptions = semesterPaperRules.exceptions || [];

  const updatePaperException = (id, patch) => {
    updateSemesterPaperOption(
      'exceptions',
      semesterPaperExceptions.map((ex) => (ex.id === id ? { ...ex, ...patch } : ex))
    );
  };

  const addPaperException = (preset = {}) => {
    updateSemesterPaperOption('exceptions', [
      ...semesterPaperExceptions,
      {
        id: `paper_exception_${Date.now().toString(36)}`,
        name: `Exception ${semesterPaperExceptions.length + 1}`,
        enabled: true,
        situation: 'any',
        applyToStreams: [],
        applyToSemesters: [],
        programmeSubjectCodes: [],
        admissionYears: [],
        effect: 'exempt',
        counts: {},
        waiveCredits: false,
        waiveDegreeTotal: false,
        clauseLabel: '',
        ...preset
      }
    ]);
  };

  const canFillKannurPaperCounts =
    /kannur/i.test(draft.universityName || '') && draft.streams.some((s) => s.id === 'FYUGP');

  const fillKannurPaperCounts = () => {
    updateDraft((prev) => {
      const rules = prev.semesterPaperRules || {};
      const grid = { ...(rules.streams?.FYUGP || {}) };
      for (const [sem, row] of Object.entries(KANNUR_FYUGP_SEMESTER_PAPER_COUNTS)) {
        grid[sem] = { ...(grid[sem] || {}), ...row };
      }
      return { ...prev, semesterPaperRules: { ...rules, streams: { ...(rules.streams || {}), FYUGP: grid } } };
    });
    setRuleScope('FYUGP');
    setStatus({ type: 'success', text: 'Filled the published Kannur counts for FYUGP, Semesters 1-6. Review and click "Save & Apply Rules".' });
  };

  const setSemesterPaperCount = (sem, catCode, value) => {
    updateDraft((prev) => {
      const rules = prev.semesterPaperRules || {};
      const grid = (isStreamScope ? rules.streams?.[ruleScope] : rules.base) || {};
      const row = { ...(grid[sem] || {}) };
      if (value.trim() === '') delete row[catCode];
      else row[catCode] = value;
      const nextGrid = { ...grid, [sem]: row };
      return {
        ...prev,
        semesterPaperRules: isStreamScope
          ? { ...rules, streams: { ...(rules.streams || {}), [ruleScope]: nextGrid } }
          : { ...rules, base: nextGrid }
      };
    });
  };

  const getDisabledMandatorySet = () => {
    const list =
      isStreamScope && Array.isArray(currentOverride.disabledMandatoryRuleIds)
        ? currentOverride.disabledMandatoryRuleIds
        : Array.isArray(draft.baseRules?.disabledMandatoryRuleIds)
          ? draft.baseRules.disabledMandatoryRuleIds
          : [];
    return new Set(list);
  };

  const toggleMandatoryExemptInScope = (ruleId, isExempt) => {
    updateDraft((prev) => {
      const currentList =
        isStreamScope && Array.isArray(prev.streamOverrides?.[ruleScope]?.disabledMandatoryRuleIds)
          ? prev.streamOverrides[ruleScope].disabledMandatoryRuleIds
          : Array.isArray(prev.baseRules?.disabledMandatoryRuleIds)
            ? prev.baseRules.disabledMandatoryRuleIds
            : [];
      const set = new Set(currentList);
      if (isExempt) set.add(ruleId);
      else set.delete(ruleId);
      const nextList = Array.from(set);

      if (!isStreamScope) {
        return {
          ...prev,
          baseRules: {
            ...prev.baseRules,
            disabledMandatoryRuleIds: nextList,
            KKS_REQUIRED: !set.has('kks_mdc')
          }
        };
      }
      const prevOverrides = prev.streamOverrides || {};
      const nextStream = {
        ...(prevOverrides[ruleScope] || {}),
        disabledMandatoryRuleIds: nextList
      };
      if (ruleId === 'kks_mdc') {
        nextStream.KKS_REQUIRED = !isExempt;
      }
      return {
        ...prev,
        streamOverrides: { ...prevOverrides, [ruleScope]: nextStream }
      };
    });
  };

  const getDisabledPathwaySet = () => {
    const list =
      isStreamScope && Array.isArray(currentOverride.disabledPathwayKeys)
        ? currentOverride.disabledPathwayKeys
        : Array.isArray(draft.baseRules?.disabledPathwayKeys)
          ? draft.baseRules.disabledPathwayKeys
          : [];
    return new Set(list);
  };

  const togglePathwayInScope = (pwKey, enabled) => {
    if (!isStreamScope) {
      updateDraft((prev) => ({
        ...prev,
        pathwayConfig: {
          ...prev.pathwayConfig,
          [pwKey]: {
            ...(prev.pathwayConfig?.[pwKey] || DEFAULT_PATHWAY_CONFIG[pwKey]),
            enabled
          }
        }
      }));
      return;
    }
    updateDraft((prev) => {
      const prevOverrides = prev.streamOverrides || {};
      const currentList = Array.isArray(prevOverrides[ruleScope]?.disabledPathwayKeys)
        ? prevOverrides[ruleScope].disabledPathwayKeys
        : Array.isArray(prev.baseRules?.disabledPathwayKeys)
          ? prev.baseRules.disabledPathwayKeys
          : [];
      const set = new Set(currentList);
      if (enabled) set.delete(pwKey);
      else set.add(pwKey);
      return {
        ...prev,
        streamOverrides: {
          ...prevOverrides,
          [ruleScope]: {
            ...(prevOverrides[ruleScope] || {}),
            disabledPathwayKeys: Array.from(set)
          }
        }
      };
    });
  };

  const clearCurrentStreamOverride = () => {
    if (!isStreamScope) return;
    updateDraft((prev) => {
      const nextOverrides = { ...(prev.streamOverrides || {}) };
      delete nextOverrides[ruleScope];
      const nextPaperStreams = { ...(prev.semesterPaperRules?.streams || {}) };
      delete nextPaperStreams[ruleScope];
      return {
        ...prev,
        streamOverrides: nextOverrides,
        semesterPaperRules: { ...prev.semesterPaperRules, streams: nextPaperStreams }
      };
    });
  };

  // Stream actions
  const moveStream = (idx, delta) => {
    const target = idx + delta;
    if (target < 0 || target >= draft.streams.length) return;
    updateDraft((prev) => {
      const list = [...prev.streams];
      const [item] = list.splice(idx, 1);
      list.splice(target, 0, item);
      return { ...prev, streams: list };
    });
  };

  const updateStreamField = (idx, field, value) => {
    updateDraft((prev) => ({
      ...prev,
      streams: prev.streams.map((s, i) => (i === idx ? { ...s, [field]: value } : s))
    }));
  };

  const removeStream = (idx) => {
    if (draft.streams.length <= 1) return;
    const removed = draft.streams[idx];
    updateDraft((prev) => {
      const list = prev.streams.filter((_, i) => i !== idx);
      const nextOverrides = { ...(prev.streamOverrides || {}) };
      const nextPaperStreams = { ...(prev.semesterPaperRules?.streams || {}) };
      if (removed?.id) {
        delete nextOverrides[removed.id];
        delete nextPaperStreams[removed.id];
      }
      return {
        ...prev,
        streams: list,
        streamOverrides: nextOverrides,
        semesterPaperRules: {
          ...prev.semesterPaperRules,
          streams: nextPaperStreams,
          // An exception written only for this stream is switched off, so it never widens to other students
          exceptions: (prev.semesterPaperRules?.exceptions || []).map((ex) => {
            if (!ex.applyToStreams.includes(removed?.id)) return ex;
            const applyToStreams = ex.applyToStreams.filter((s) => s !== removed.id);
            return { ...ex, applyToStreams, enabled: ex.enabled !== false && applyToStreams.length > 0 };
          })
        }
      };
    });
    if (removed?.id === ruleScope) setRuleScope('BASE');
  };

  const handleAddStream = () => {
    const cleanId = String(newStreamId || '')
      .trim()
      .toUpperCase()
      .replace(/[^A-Z0-9_-]/g, '');
    if (cleanId.length < 2) {
      setStatus({ type: 'error', text: 'Stream code must be at least 2 characters (e.g. BVOC, PG).' });
      return;
    }
    if (draft.streams.some((s) => s.id === cleanId)) {
      setStatus({ type: 'error', text: `Stream "${cleanId}" already exists.` });
      return;
    }
    const kws = splitCsvList(newStreamKeywords || cleanId, { upper: true });
    updateDraft((prev) => ({
      ...prev,
      streams: [
        ...prev.streams,
        {
          id: cleanId,
          label: newStreamLabel.trim() || cleanId,
          keywords: kws.length > 0 ? kws : [cleanId],
          color: STREAM_COLOR_PALETTES[newStreamColor] ? newStreamColor : 'emerald',
          enabled: true
        }
      ]
    }));
    setNewStreamId('');
    setNewStreamLabel('');
    setNewStreamKeywords('');
    setStatus({ type: 'success', text: `Added stream "${cleanId}". Click "Save & Apply Rules" to activate.` });
  };

  // Foundation category CRUD
  const updateFoundationCat = (idx, field, value) => {
    updateDraft((prev) => {
      const list = [...(prev.courseClassification?.foundationCategories || [])];
      const oldItem = list[idx];
      if (!oldItem) return prev;
      const nextItem = { ...oldItem, [field]: value };
      list[idx] = nextItem;
      const nextBreakdown = { ...(prev.baseRules?.FOUNDATION_BREAKDOWN || {}) };
      if (field === 'minCredits') {
        nextBreakdown[oldItem.code] = value === '' ? 0 : Number(value) || 0;
      }
      return {
        ...prev,
        courseClassification: {
          ...prev.courseClassification,
          foundationCategories: list
        },
        baseRules: {
          ...prev.baseRules,
          FOUNDATION_BREAKDOWN: nextBreakdown
        }
      };
    });
  };

  const removeFoundationCat = (idx) => {
    const removed = foundationCategories[idx];
    if (!removed) return;
    updateDraft((prev) => {
      const nextList = (prev.courseClassification?.foundationCategories || []).filter((_, i) => i !== idx);
      const nextBreakdown = { ...(prev.baseRules?.FOUNDATION_BREAKDOWN || {}) };
      delete nextBreakdown[removed.code];
      return {
        ...prev,
        courseClassification: {
          ...prev.courseClassification,
          foundationCategories: nextList
        },
        baseRules: {
          ...prev.baseRules,
          FOUNDATION_BREAKDOWN: nextBreakdown
        }
      };
    });
  };

  const handleAddFoundationCat = () => {
    const code = String(newCatCode || '')
      .trim()
      .toUpperCase()
      .replace(/[^A-Z0-9]/g, '');
    if (code.length < 2) {
      setStatus({ type: 'error', text: 'Category code must be at least 2 characters (e.g. GE, IDC, MIL).' });
      return;
    }
    if (foundationCategories.some((c) => c.code === code)) {
      setStatus({ type: 'error', text: `Foundation category "${code}" already exists.` });
      return;
    }
    const minCr = Math.max(0, Number(newCatMinCredits) || 0);
    const courseCrRaw = newCatCourseCredits.trim();
    const courseCr = courseCrRaw ? Math.max(0.5, Number(courseCrRaw) || 0) : null;
    const aliases = splitCsvList(newCatAliases, { upper: true }).filter((a) => a !== code);
    updateDraft((prev) => ({
      ...prev,
      courseClassification: {
        ...prev.courseClassification,
        foundationCategories: [
          ...(prev.courseClassification?.foundationCategories || []),
          {
            code,
            label: newCatLabel.trim() || code,
            minCredits: minCr,
            courseCredits: courseCr,
            aliases
          }
        ]
      },
      baseRules: {
        ...prev.baseRules,
        FOUNDATION_BREAKDOWN: {
          ...(prev.baseRules?.FOUNDATION_BREAKDOWN || {}),
          [code]: minCr
        }
      }
    }));
    setNewCatCode('');
    setNewCatLabel('');
    setNewCatMinCredits('6');
    setNewCatCourseCredits('');
    setNewCatAliases('');
    setStatus({ type: 'success', text: `Added foundation category "${code}". Update Foundation Total Min Credits if needed and save.` });
  };

  // Mandatory rules CRUD
  const updateMandatoryRule = (idx, field, value) => {
    updateDraft((prev) => ({
      ...prev,
      mandatoryCourses: (prev.mandatoryCourses || []).map((r, i) =>
        i === idx ? { ...r, [field]: value } : r
      )
    }));
  };

  const toggleMandatoryRuleCategory = (idx, catCode) => {
    updateDraft((prev) => ({
      ...prev,
      mandatoryCourses: (prev.mandatoryCourses || []).map((r, i) => {
        if (i !== idx) return r;
        const set = new Set(Array.isArray(r.allowedCategories) ? r.allowedCategories : []);
        if (set.has(catCode)) set.delete(catCode);
        else set.add(catCode);
        return { ...r, allowedCategories: Array.from(set) };
      })
    }));
  };

  const removeMandatoryRule = (idx) => {
    const removed = mandatoryCourses[idx];
    updateDraft((prev) => {
      const nextRules = (prev.mandatoryCourses || []).filter((_, i) => i !== idx);
      const nextBaseDisabled = (prev.baseRules?.disabledMandatoryRuleIds || []).filter(
        (id) => id !== removed?.id
      );
      return {
        ...prev,
        mandatoryCourses: nextRules,
        baseRules: {
          ...prev.baseRules,
          disabledMandatoryRuleIds: nextBaseDisabled
        }
      };
    });
  };

  const handleAddMandatoryRule = () => {
    const cleanName = newMandName.trim();
    if (!cleanName) {
      setStatus({ type: 'error', text: 'Enter a name for the mandatory course rule (e.g. Environmental Studies).' });
      return;
    }
    const baseId = makeSlug(cleanName) || 'mandatory_rule';
    let id = baseId;
    let suffix = 2;
    while (mandatoryCourses.some((r) => r.id === id)) {
      id = `${baseId}_${suffix}`;
      suffix += 1;
    }
    const allowedCategories = newMandAnyCat ? [] : [...newMandCats];
    updateDraft((prev) => ({
      ...prev,
      mandatoryCourses: [
        ...(prev.mandatoryCourses || []),
        {
          id,
          name: cleanName,
          enabled: true,
          appliesToExit: newMandExit,
          allowedCategories,
          minCourses: 1,
          targetSemester: 0,
          subjectCodes: [],
          explicitCourseCodes: [],
          titleKeywords: splitCsvList(newMandKeywords, { upper: false }),
          clauseLabel: newMandClause.trim()
        }
      ]
    }));
    setNewMandName('');
    setNewMandKeywords('');
    setNewMandClause('');
    setStatus({
      type: 'success',
      text: `Added mandatory course rule "${cleanName}" (${allowedCategories.length ? allowedCategories.join(', ') : 'ANY category'}). Click "Save & Apply Rules" to activate.`
    });
  };

  const handleSave = () => {
    for (const ex of semesterPaperExceptions) {
      const bad = Object.entries(ex.counts).find(([, value]) => !parsePaperCountRule(value));
      const problem = !hasSemesterPaperExceptionCondition(ex)
        ? 'choose which students it applies to'
        : ex.effect === 'counts' && Object.keys(ex.counts).length === 0
          ? 'enter at least one paper count'
          : bad
            ? `${bad[0]} has "${bad[1]}". Use a count such as 2, 1-2, 2+ or 0`
            : '';
      if (ex.enabled !== false && problem) {
        setActiveTab('semesterPapers');
        setStatus({ type: 'error', text: `Not saved: exception "${ex.name}" - ${problem}.` });
        return;
      }
    }
    for (const { scope, grid } of semesterPaperGrids) {
      for (const [sem, row] of Object.entries(grid)) {
        const bad = Object.entries(row).find(([, value]) => !parsePaperCountRule(value));
        if (bad) {
          setActiveTab('semesterPapers');
          setRuleScope(scope);
          setStatus({ type: 'error', text: `Not saved: Semester ${sem} ${bad[0]} has "${bad[1]}". Use a count such as 2, 1-2, 2+ or 0.` });
          return;
        }
      }
    }
    const saved = saveFyugpRulesConfig(draft);
    const reloadedStore = loadUniversityProfilesStore();
    setProfilesStore(reloadedStore);
    setDraft(saved);
    setIsDirty(false);
    setStatus({ type: 'success', text: `Saved "${saved.universityName}" rules and applied live across the portal.` });
    if (typeof onSaved === 'function') {
      onSaved(saved);
    }
  };

  const handleResetDefaults = () => {
    const restored = resetFyugpRulesConfig();
    const reloadedStore = loadUniversityProfilesStore();
    setProfilesStore(reloadedStore);
    setDraft(restored);
    setRuleScope('BASE');
    setIsDirty(false);
    setConfirmReset(false);
    setStatus({ type: 'success', text: 'Restored default Kannur University FYUGP / FYIMP / SLL profile.' });
    if (typeof onSaved === 'function') {
      onSaved(restored);
    }
  };

  const handleExportJson = () => {
    const clean = exportCleanUniversityProfileJson(draft);
    const blob = new Blob([JSON.stringify(clean, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${clean.id || 'university_rules'}_${new Date().toISOString().slice(0, 10)}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    setStatus({ type: 'success', text: `Exported "${clean.universityName}" profile JSON.` });
  };

  const handleImportJson = async (file) => {
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text);
      const sanitized = sanitizeFyugpRulesConfig(parsed);
      setDraft(sanitized);
      setIsDirty(true);
      setStatus({ type: 'success', text: `Imported "${file.name}" as "${sanitized.universityName}". Review and click "Save & Apply Rules".` });
    } catch (err) {
      setStatus({ type: 'error', text: err?.message || 'Invalid rules JSON file.' });
    } finally {
      if (importInputRef.current) importInputRef.current.value = '';
    }
  };

  const liveTestResult = detectProgrammeStream(testTerm, draft);
  const liveTestPalette = (() => {
    const m = draft.streams.find((s) => s.id === liveTestResult.tag);
    return STREAM_COLOR_PALETTES[m?.color || 'slate'] || STREAM_COLOR_PALETTES.slate;
  })();

  const disabledMandatorySet = getDisabledMandatorySet();
  const disabledPathwaySet = getDisabledPathwaySet();

  const renderNumberField = (key, label, { step = 1, hint = '' } = {}) => {
    const overridden = isRuleOverridden(key);
    return (
      <div key={key}>
        <label style={editorStyles.fieldLabel}>
          {label}
          {overridden && (
            <span style={{ color: '#0d9488', marginLeft: '5px', fontWeight: 800 }}>• Custom</span>
          )}
        </label>
        <input
          type="number"
          step={step}
          value={getRuleValue(key)}
          onChange={(e) => setRuleValue(key, e.target.value)}
          style={{
            ...editorStyles.input,
            borderColor: overridden ? '#0d9488' : 'var(--line)'
          }}
        />
        {hint && (
          <div style={{ fontSize: '10.5px', color: 'var(--muted)', marginTop: '2px' }}>{hint}</div>
        )}
      </div>
    );
  };

  const renderScopeBar = () => (
    <div style={{
      display: 'flex',
      justifyContent: 'space-between',
      alignItems: 'center',
      gap: '8px',
      flexWrap: 'wrap',
      padding: '10px 12px',
      borderRadius: '10px',
      border: '1px solid var(--line)',
      backgroundColor: 'var(--bg)'
    }}>
      <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap', alignItems: 'center' }}>
        <span style={{ fontSize: '11.5px', fontWeight: 700, color: 'var(--muted)', marginRight: '2px' }}>
          Editing Rules For:
        </span>
        <button
          type="button"
          onClick={() => setRuleScope('BASE')}
          style={{
            ...editorStyles.btn,
            padding: '4px 10px',
            fontSize: '11.5px',
            borderRadius: '999px',
            borderColor: ruleScope === 'BASE' ? 'var(--accent)' : 'var(--line)',
            backgroundColor: ruleScope === 'BASE' ? 'var(--accent-soft)' : 'var(--panel)',
            color: ruleScope === 'BASE' ? 'var(--accent-glow, var(--accent))' : 'var(--ink)'
          }}
        >
          Base Rules (All Streams)
        </button>
        {draft.streams.map((s) => {
          const active = ruleScope === s.id;
          const hasOv =
            Object.keys(draft.streamOverrides?.[s.id] || {}).length > 0 || hasStreamPaperCounts(s.id);
          const p = STREAM_COLOR_PALETTES[s.color] || STREAM_COLOR_PALETTES.slate;
          return (
            <button
              key={s.id}
              type="button"
              onClick={() => setRuleScope(s.id)}
              style={{
                ...editorStyles.btn,
                padding: '4px 10px',
                fontSize: '11.5px',
                borderRadius: '999px',
                borderColor: active ? p.border : 'var(--line)',
                backgroundColor: active ? p.bg : 'var(--panel)',
                color: active ? p.color : 'var(--ink)'
              }}
            >
              {s.id}
              {hasOv && <span style={{ width: '6px', height: '6px', borderRadius: '50%', backgroundColor: '#0d9488' }} />}
            </button>
          );
        })}
      </div>

      {isStreamScope && hasStreamOverride && (
        <button
          type="button"
          style={{ ...editorStyles.btn, padding: '4px 9px', fontSize: '11px', color: '#dc2626' }}
          onClick={clearCurrentStreamOverride}
        >
          Reset {ruleScope} Overrides
        </button>
      )}
    </div>
  );

  return (
    <div style={editorStyles.container}>
      <input
        ref={importInputRef}
        type="file"
        data-no-drop
        accept=".json,application/json"
        onChange={(e) => handleImportJson(e.target.files?.[0])}
        style={{ display: 'none' }}
      />

      {/* Header Action Bar */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '9px' }}>
          <div style={{
            width: '34px',
            height: '34px',
            borderRadius: '9px',
            backgroundColor: 'var(--accent-soft)',
            color: 'var(--accent-glow, var(--accent))',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center'
          }}>
            <SlidersHorizontal size={17} />
          </div>
          <div>
            <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 800 }}>
              Multi-University Academic Rules &amp; Stream Engine
            </h3>
            <p style={{ margin: '2px 0 0 0', fontSize: '11.5px', color: 'var(--muted)' }}>
              Create separate profiles per university with custom course categories, prefixes, credits, mandatory courses (any category!), and pathways.
            </p>
          </div>
        </div>

        <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap', alignItems: 'center' }}>
          <button type="button" style={editorStyles.btn} onClick={handleExportJson}>
            <Download size={13} /> Export JSON
          </button>
          <button type="button" style={editorStyles.btn} onClick={() => importInputRef.current?.click()}>
            <Upload size={13} /> Import JSON
          </button>
          {!confirmReset ? (
            <button type="button" style={editorStyles.btn} onClick={() => setConfirmReset(true)}>
              <RotateCcw size={13} /> Reset Defaults
            </button>
          ) : (
            <>
              <button type="button" style={editorStyles.dangerBtn} onClick={handleResetDefaults}>
                Confirm Reset
              </button>
              <button type="button" style={editorStyles.btn} onClick={() => setConfirmReset(false)}>
                Cancel
              </button>
            </>
          )}
          <button
            type="button"
            style={{ ...editorStyles.primaryBtn, opacity: isDirty ? 1 : 0.85 }}
            onClick={handleSave}
          >
            <Save size={13} /> {isDirty ? 'Save & Apply Rules*' : 'Save & Apply Rules'}
          </button>
          {onClose && (
            <button
              type="button"
              onClick={onClose}
              aria-label="Close rules editor"
              style={{ ...editorStyles.btn, padding: '6px' }}
            >
              <X size={16} />
            </button>
          )}
        </div>
      </div>

      {/* University Profile Switcher Bar */}
      <div style={{
        ...editorStyles.card,
        padding: '11px 13px',
        backgroundColor: 'var(--bg)',
        display: 'flex',
        flexDirection: 'column',
        gap: '10px'
      }}>
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: '10px', alignItems: 'end', justifyContent: 'space-between' }}>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '10px', alignItems: 'end', flex: 1, minWidth: '280px' }}>
            <div style={{ minWidth: '230px', flex: '1 1 240px' }}>
              <label style={editorStyles.fieldLabel}>
                <Building2 size={11} style={{ display: 'inline', verticalAlign: '-1px', marginRight: '4px' }} />
                Active University Profile ({profilesStore.profiles.length})
              </label>
              <select
                value={profilesStore.activeProfileId}
                onChange={(e) => handleSwitchProfile(e.target.value)}
                style={{ ...editorStyles.input, backgroundColor: 'var(--panel)', fontWeight: 700 }}
              >
                {profilesStore.profiles.map((p) => (
                  <option key={p.id} value={p.id}>
                    {p.universityName} — {p.schemeName}
                  </option>
                ))}
              </select>
            </div>
            <div style={{ minWidth: '170px', flex: '1 1 180px' }}>
              <label style={editorStyles.fieldLabel}>University Name</label>
              <input
                type="text"
                value={draft.universityName || ''}
                onChange={(e) => updateDraft((prev) => ({ ...prev, universityName: e.target.value }))}
                style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
              />
            </div>
            <div style={{ minWidth: '170px', flex: '1 1 180px' }}>
              <label style={editorStyles.fieldLabel}>Regulation / Scheme Name</label>
              <input
                type="text"
                value={draft.schemeName || ''}
                onChange={(e) => updateDraft((prev) => ({ ...prev, schemeName: e.target.value }))}
                style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
              />
            </div>
          </div>

          <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap', alignItems: 'center' }}>
            <button
              type="button"
              style={{ ...editorStyles.btn, borderColor: 'var(--accent)', color: 'var(--accent-glow, var(--accent))' }}
              onClick={() => setShowNewProfile((v) => !v)}
            >
              <Plus size={13} /> New University
            </button>
            <button type="button" style={editorStyles.btn} onClick={handleCloneActiveProfile}>
              <Copy size={13} /> Clone
            </button>
            {profilesStore.profiles.length > 1 && (
              !confirmDeleteProfile ? (
                <button
                  type="button"
                  style={{ ...editorStyles.btn, color: '#dc2626' }}
                  onClick={() => setConfirmDeleteProfile(true)}
                >
                  <Trash2 size={13} /> Delete
                </button>
              ) : (
                <>
                  <button type="button" style={editorStyles.dangerBtn} onClick={handleDeleteActiveProfile}>
                    Confirm Delete
                  </button>
                  <button type="button" style={editorStyles.btn} onClick={() => setConfirmDeleteProfile(false)}>
                    Cancel
                  </button>
                </>
              )
            )}
          </div>
        </div>

        {/* Active Profile Live Summary Strip */}
        <div style={{
          display: 'flex',
          flexWrap: 'wrap',
          gap: '8px',
          alignItems: 'center',
          paddingTop: '8px',
          borderTop: '1px solid var(--line)',
          fontSize: '11px',
          color: 'var(--muted)'
        }}>
          <span style={{ padding: '2px 8px', borderRadius: '999px', backgroundColor: 'var(--panel)', border: '1px solid var(--line)' }}>
            Streams: <strong style={{ color: 'var(--ink)' }}>{(draft.streams || []).filter((s) => s.enabled !== false).length}</strong>
          </span>
          <span style={{ padding: '2px 8px', borderRadius: '999px', backgroundColor: 'var(--panel)', border: '1px solid var(--line)' }}>
            Foundation: <strong style={{ color: 'var(--ink)' }}>{draft.baseRules?.FOUNDATION_TOTAL_CREDITS ?? 0} cr ({foundationCategories.length} baskets)</strong>
          </span>
          <span style={{ padding: '2px 8px', borderRadius: '999px', backgroundColor: 'var(--panel)', border: '1px solid var(--line)' }}>
            3-Yr / 4-Yr Exit: <strong style={{ color: 'var(--ink)' }}>{draft.baseRules?.ENABLE_3YR_EXIT === false ? 'Off' : `${draft.baseRules?.EXIT_3YR_MIN_CREDITS ?? 0} cr`} / {draft.baseRules?.ENABLE_4YR_EXIT === false ? 'Off' : `${draft.baseRules?.EXIT_4YR_MIN_CREDITS ?? 0} cr`}</strong>
          </span>
          <span style={{ padding: '2px 8px', borderRadius: '999px', backgroundColor: 'var(--panel)', border: '1px solid var(--line)' }}>
            Internship: <strong style={{ color: 'var(--ink)' }}>{draft.baseRules?.INTERNSHIP_REQUIRED === false ? 'Optional' : `${draft.baseRules?.INTERNSHIP_CREDITS ?? 0} cr${(draft.baseRules?.INTERNSHIP_DUE_BY_SEMESTER ?? 0) > 0 ? ` by S${draft.baseRules.INTERNSHIP_DUE_BY_SEMESTER}` : ''}`}</strong>
          </span>
          <span style={{ padding: '2px 8px', borderRadius: '999px', backgroundColor: 'var(--panel)', border: '1px solid var(--line)' }}>
            Mandatory: <strong style={{ color: 'var(--ink)' }}>{mandatoryCourses.filter((r) => r.enabled !== false).length}</strong>
          </span>
          <span style={{ padding: '2px 8px', borderRadius: '999px', backgroundColor: 'var(--panel)', border: '1px solid var(--line)' }}>
            Restrictions: <strong style={{ color: 'var(--ink)' }}>{courseRestrictionRules.filter((r) => r.enabled !== false).length}</strong>
          </span>
          <span style={{ padding: '2px 8px', borderRadius: '999px', backgroundColor: 'var(--panel)', border: '1px solid var(--line)' }}>
            Stream Overrides: <strong style={{ color: '#0d9488' }}>{Object.keys(draft.streamOverrides || {}).filter((k) => Object.keys(draft.streamOverrides[k] || {}).length > 0).length}</strong>
          </span>
        </div>

        {showNewProfile && (
          <div style={{
            paddingTop: '10px',
            borderTop: '1px dashed var(--line)',
            display: 'grid',
            gridTemplateColumns: '1.2fr 1.1fr 1.3fr auto auto',
            gap: '8px',
            alignItems: 'end'
          }}>
            <div>
              <label style={editorStyles.fieldLabel}>New University Name</label>
              <input
                type="text"
                placeholder="e.g. University of Calicut"
                value={newUnivName}
                onChange={(e) => setNewUnivName(e.target.value)}
                style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
              />
            </div>
            <div>
              <label style={editorStyles.fieldLabel}>Regulation / Scheme</label>
              <input
                type="text"
                placeholder="e.g. CU-FYUGP 2024"
                value={newSchemeName}
                onChange={(e) => setNewSchemeName(e.target.value)}
                style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
              />
            </div>
            <div>
              <label style={editorStyles.fieldLabel}>Starter Template</label>
              <select
                value={newUnivTemplate}
                onChange={(e) => setNewUnivTemplate(e.target.value)}
                style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
              >
                <option value="generic_nep">Generic NEP-2020 (Mandatory in VAC, +GE)</option>
                <option value="clone">Clone Current Profile</option>
                <option value="kannur">Kannur University FYUGP 2024</option>
                <option value="blank">Minimal / Blank (0 Mandatory Rules)</option>
              </select>
            </div>
            <button type="button" style={editorStyles.primaryBtn} onClick={handleCreateProfile}>
              Create
            </button>
            <button type="button" style={editorStyles.btn} onClick={() => setShowNewProfile(false)}>
              Cancel
            </button>
          </div>
        )}
      </div>

      {/* Status alert */}
      {status && (
        <div
          role="status"
          style={{
            display: 'flex',
            alignItems: 'center',
            gap: '8px',
            padding: '9px 12px',
            borderRadius: '9px',
            fontSize: '12px',
            fontWeight: 600,
            backgroundColor: status.type === 'error' ? 'rgba(239, 68, 68, 0.1)' : 'rgba(16, 185, 129, 0.12)',
            border: `1px solid ${status.type === 'error' ? 'rgba(239, 68, 68, 0.3)' : 'rgba(16, 185, 129, 0.3)'}`,
            color: status.type === 'error' ? 'var(--danger-ink)' : 'var(--success-ink)'
          }}
        >
          {status.type === 'error' ? <AlertCircle size={15} /> : <CheckCircle2 size={15} />}
          <span>{status.text}</span>
        </div>
      )}

      {/* Sub-tabs */}
      <div data-tool-tabs style={{ display: 'flex', gap: '6px', flexWrap: 'wrap', borderBottom: '1px solid var(--line)', paddingBottom: '10px' }}>
        {TABS.map((tab) => {
          const Icon = tab.icon;
          const active = activeTab === tab.key;
          return (
            <button
              key={tab.key}
              type="button"
              aria-pressed={active} onClick={() => setActiveTab(tab.key)}
              style={{
                ...editorStyles.btn,
                padding: '6px 12px',
                fontSize: '12px',
                borderColor: active ? 'var(--accent)' : 'var(--line)',
                backgroundColor: active ? 'var(--accent-soft)' : 'var(--panel)',
                color: active ? 'var(--accent-glow, var(--accent))' : 'var(--muted)'
              }}
            >
              <Icon size={13} /> {tab.label}
              {tab.key === 'streams' && (
                <span style={{ fontSize: '10.5px', opacity: 0.85 }}>({(draft.streams || []).length})</span>
              )}
              {tab.key === 'categories' && (
                <span style={{ fontSize: '10.5px', opacity: 0.85 }}>({foundationCategories.length})</span>
              )}
              {tab.key === 'mandatory' && (
                <span style={{ fontSize: '10.5px', opacity: 0.85 }}>({mandatoryCourses.length})</span>
              )}
              {tab.key === 'semesterPapers' && (
                <span style={{ fontSize: '10.5px', opacity: 0.85 }}>({semesterPaperSetCount})</span>
              )}
              {tab.key === 'restrictions' && (
                <span style={{ fontSize: '10.5px', opacity: 0.85 }}>({courseRestrictionRules.length})</span>
              )}
              {tab.key === 'pathways' && (
                <span style={{ fontSize: '10.5px', opacity: 0.85 }}>({PATHWAY_KEYS.filter((k) => pathwayConfig[k]?.enabled !== false).length + customPathways.filter((p) => p.enabled !== false).length})</span>
              )}
            </button>
          );
        })}
      </div>

      {/* Tab 1: Stream Detection */}
      {activeTab === 'streams' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>
              Stream Priority &amp; Keyword Rules (Top Match Wins Primary Tag)
            </h4>
            <p style={{ margin: '0 0 12px 0', fontSize: '11.5px', color: 'var(--muted)' }}>
              When a <strong>Program Term Name</strong> matches multiple streams (e.g. an SLL-FYUGP student), the higher-ranked enabled stream becomes the primary tag and all matching tags are kept.
            </p>

            <div style={{ display: 'flex', flexDirection: 'column', gap: '9px' }}>
              {draft.streams.map((stream, idx) => {
                const pal = STREAM_COLOR_PALETTES[stream.color] || STREAM_COLOR_PALETTES.slate;
                return (
                  <div
                    key={stream.id}
                    style={{
                      border: `1px solid ${stream.enabled ? pal.border : 'var(--line)'}`,
                      backgroundColor: 'var(--bg)',
                      borderRadius: '10px',
                      padding: '10px 12px',
                      display: 'grid',
                      gridTemplateColumns: 'auto 1fr 1.6fr auto auto',
                      gap: '10px',
                      alignItems: 'center',
                      opacity: stream.enabled ? 1 : 0.6
                    }}
                  >
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '4px', alignItems: 'center' }}>
                      <span style={{
                        padding: '3px 8px',
                        borderRadius: '999px',
                        fontSize: '11px',
                        fontWeight: 800,
                        backgroundColor: pal.bg,
                        border: `1px solid ${pal.border}`,
                        color: pal.color
                      }}>
                        #{idx + 1} {stream.id}
                      </span>
                      <label style={{ fontSize: '10.5px', color: 'var(--muted)', display: 'inline-flex', alignItems: 'center', gap: '4px', cursor: 'pointer' }}>
                        <input
                          type="checkbox"
                          checked={stream.enabled !== false}
                          onChange={(e) => updateStreamField(idx, 'enabled', e.target.checked)}
                        />
                        Active
                      </label>
                    </div>

                    <div>
                      <label style={editorStyles.fieldLabel}>Display Label</label>
                      <input
                        type="text"
                        value={stream.label}
                        onChange={(e) => updateStreamField(idx, 'label', e.target.value)}
                        style={editorStyles.input}
                      />
                    </div>

                    <div>
                      <label style={editorStyles.fieldLabel}>Match Keywords (comma-separated)</label>
                      <input
                        type="text"
                        value={Array.isArray(stream.keywords) ? stream.keywords.join(', ') : ''}
                        onChange={(e) => updateStreamField(idx, 'keywords', splitCsvList(e.target.value, { upper: true }))}
                        style={editorStyles.input}
                      />
                    </div>

                    <div>
                      <label style={editorStyles.fieldLabel}>Badge Color</label>
                      <select
                        value={stream.color}
                        onChange={(e) => updateStreamField(idx, 'color', e.target.value)}
                        style={{ ...editorStyles.input, width: '112px' }}
                      >
                        {Object.entries(STREAM_COLOR_PALETTES).map(([k, v]) => (
                          <option key={k} value={k}>{v.label}</option>
                        ))}
                      </select>
                    </div>

                    <div style={{ display: 'flex', flexDirection: 'column', gap: '4px', alignItems: 'flex-end' }}>
                      <div style={{ display: 'flex', gap: '4px', alignItems: 'center' }}>
                        <button
                          type="button"
                          onClick={() => { setRuleScope(stream.id); setActiveTab('credits'); }}
                          title={`Configure credit & exit overrides for ${stream.id}`}
                          style={{ ...editorStyles.btn, padding: '4px 8px', fontSize: '10.5px', borderColor: '#0d9488', color: '#0d9488' }}
                        >
                          Rules →
                        </button>
                        <button
                          type="button"
                          disabled={idx === 0}
                          onClick={() => moveStream(idx, -1)}
                          title="Move priority up"
                          style={{ ...editorStyles.btn, padding: '5px', opacity: idx === 0 ? 0.4 : 1 }}
                        >
                          <ArrowUp size={13} />
                        </button>
                        <button
                          type="button"
                          disabled={idx === draft.streams.length - 1}
                          onClick={() => moveStream(idx, 1)}
                          title="Move priority down"
                          style={{ ...editorStyles.btn, padding: '5px', opacity: idx === draft.streams.length - 1 ? 0.4 : 1 }}
                        >
                          <ArrowDown size={13} />
                        </button>
                        <button
                          type="button"
                          disabled={draft.streams.length <= 1}
                          onClick={() => removeStream(idx)}
                          title="Remove stream"
                          style={{ ...editorStyles.btn, padding: '5px', color: '#dc2626', opacity: draft.streams.length <= 1 ? 0.4 : 1 }}
                        >
                          <Trash2 size={13} />
                        </button>
                      </div>
                      <span style={{ fontSize: '10px', color: Object.keys(draft.streamOverrides?.[stream.id] || {}).length > 0 ? '#0d9488' : 'var(--muted)', fontWeight: 700 }}>
                        {Object.keys(draft.streamOverrides?.[stream.id] || {}).length > 0
                          ? `${Object.keys(draft.streamOverrides[stream.id]).length} custom override(s)`
                          : 'Inherits base rules'}
                      </span>
                    </div>
                  </div>
                );
              })}
            </div>

            {/* Add new custom stream */}
            <div style={{ marginTop: '14px', paddingTop: '12px', borderTop: '1px dashed var(--line)' }}>
              <div style={{ fontSize: '12px', fontWeight: 700, marginBottom: '8px' }}>+ Add Custom Programme Stream</div>
              <div style={{ display: 'grid', gridTemplateColumns: '120px 1fr 1.4fr 120px auto', gap: '8px', alignItems: 'end' }}>
                <div>
                  <label style={editorStyles.fieldLabel}>Code</label>
                  <input
                    type="text"
                    placeholder="e.g. BVOC"
                    value={newStreamId}
                    onChange={(e) => setNewStreamId(e.target.value)}
                    style={editorStyles.input}
                  />
                </div>
                <div>
                  <label style={editorStyles.fieldLabel}>Display Label</label>
                  <input
                    type="text"
                    placeholder="B.Voc Programme"
                    value={newStreamLabel}
                    onChange={(e) => setNewStreamLabel(e.target.value)}
                    style={editorStyles.input}
                  />
                </div>
                <div>
                  <label style={editorStyles.fieldLabel}>Keywords (comma-separated)</label>
                  <input
                    type="text"
                    placeholder="BVOC, B.VOC, VOCATIONAL"
                    value={newStreamKeywords}
                    onChange={(e) => setNewStreamKeywords(e.target.value)}
                    style={editorStyles.input}
                  />
                </div>
                <div>
                  <label style={editorStyles.fieldLabel}>Color</label>
                  <select
                    value={newStreamColor}
                    onChange={(e) => setNewStreamColor(e.target.value)}
                    style={editorStyles.input}
                  >
                    {Object.entries(STREAM_COLOR_PALETTES).map(([k, v]) => (
                      <option key={k} value={k}>{v.label}</option>
                    ))}
                  </select>
                </div>
                <button type="button" style={editorStyles.primaryBtn} onClick={handleAddStream}>
                  <Plus size={13} /> Add
                </button>
              </div>
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>Live Stream Detection Tester</h4>
            <input
              type="text"
              value={testTerm}
              onChange={(e) => setTestTerm(e.target.value)}
              placeholder="Paste any Program Term Name to test live matching..."
              style={editorStyles.input}
            />
            <div style={{ marginTop: '9px', display: 'flex', gap: '10px', flexWrap: 'wrap', alignItems: 'center', fontSize: '12px' }}>
              <span style={{ color: 'var(--muted)' }}>Detected Primary Tag:</span>
              <span style={{
                padding: '3px 10px',
                borderRadius: '999px',
                fontWeight: 800,
                backgroundColor: liveTestPalette.bg,
                border: `1px solid ${liveTestPalette.border}`,
                color: liveTestPalette.color
              }}>
                {liveTestResult.tag}
              </span>
              <span style={{ color: 'var(--muted)' }}>
                All Matching Tags: <strong>{liveTestResult.tags.length > 0 ? liveTestResult.tags.join(', ') : 'None (Other)'}</strong>
              </span>
              {liveTestResult.admissionYearFromTerm && (
                <span style={{ color: 'var(--muted)' }}>
                  Admission Year: <strong>{liveTestResult.admissionYearFromTerm}</strong>
                </span>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Tab 2: Course Categories & Code Parsing */}
      {activeTab === 'categories' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>Course Code Parsing &amp; University Prefixes</h4>
            <p style={{ margin: '0 0 10px 0', fontSize: '11.5px', color: 'var(--muted)' }}>
              Define how this university formats course codes (e.g. <code>KU1DSCBOT101</code>, <code>CU2VACENV101</code>, <code>MG3CORECHE201</code>).
            </p>
            <div style={editorStyles.fieldGrid}>
              <div>
                <label style={editorStyles.fieldLabel}>University Code Prefixes (comma-separated)</label>
                <input
                  type="text"
                  placeholder="e.g. KU, CU, MG, MGU"
                  value={(draft.courseClassification?.universityPrefixes || []).join(', ')}
                  onChange={(e) =>
                    updateDraft((prev) => ({
                      ...prev,
                      courseClassification: {
                        ...prev.courseClassification,
                        universityPrefixes: splitCsvList(e.target.value, { upper: true })
                      }
                    }))
                  }
                  style={editorStyles.input}
                />
              </div>
              <div>
                <label style={editorStyles.fieldLabel}>Discipline Category Codes</label>
                <input
                  type="text"
                  placeholder="DSC, DSE, CORE, ELEC, CAP, PRO"
                  value={(draft.courseClassification?.disciplineCategories || []).join(', ')}
                  onChange={(e) =>
                    updateDraft((prev) => ({
                      ...prev,
                      courseClassification: {
                        ...prev.courseClassification,
                        disciplineCategories: splitCsvList(e.target.value, { upper: true })
                      }
                    }))
                  }
                  style={editorStyles.input}
                />
              </div>
              <div>
                <label style={editorStyles.fieldLabel}>Major / Minor Pool Categories</label>
                <input
                  type="text"
                  placeholder="DSC, DSE"
                  value={(draft.courseClassification?.majorPoolCategories || []).join(', ')}
                  onChange={(e) =>
                    updateDraft((prev) => ({
                      ...prev,
                      courseClassification: {
                        ...prev.courseClassification,
                        majorPoolCategories: splitCsvList(e.target.value, { upper: true })
                      }
                    }))
                  }
                  style={editorStyles.input}
                />
              </div>
              <div>
                <label style={editorStyles.fieldLabel}>Upper-Level Course Cutoff (L300+)</label>
                <input
                  type="number"
                  step={50}
                  value={draft.courseClassification?.level300Min ?? 300}
                  onChange={(e) =>
                    updateDraft((prev) => ({
                      ...prev,
                      courseClassification: {
                        ...prev.courseClassification,
                        level300Min: Number(e.target.value) || 300
                      }
                    }))
                  }
                  style={editorStyles.input}
                />
              </div>
              <div>
                <label style={editorStyles.fieldLabel}>Honours / Research Project Categories</label>
                <input
                  type="text"
                  placeholder="PRO, PRJ, RES, CAP, DIS"
                  value={(draft.courseClassification?.projectCategories || []).join(', ')}
                  onChange={(e) =>
                    updateDraft((prev) => ({
                      ...prev,
                      courseClassification: {
                        ...prev.courseClassification,
                        projectCategories: splitCsvList(e.target.value, { upper: true })
                      }
                    }))
                  }
                  style={editorStyles.input}
                />
              </div>
              <div>
                <label style={editorStyles.fieldLabel}>Vocational Minor Keywords</label>
                <input
                  type="text"
                  placeholder="VOC, BVOC, VOCATIONAL"
                  value={(draft.courseClassification?.vocationalMinorKeywords || []).join(', ')}
                  onChange={(e) =>
                    updateDraft((prev) => ({
                      ...prev,
                      courseClassification: {
                        ...prev.courseClassification,
                        vocationalMinorKeywords: splitCsvList(e.target.value, { upper: true })
                      }
                    }))
                  }
                  style={editorStyles.input}
                />
              </div>
              <div>
                <label style={editorStyles.fieldLabel}>Vocational Subject Codes (optional)</label>
                <input
                  type="text"
                  placeholder="e.g. VBC, BVO"
                  value={(draft.courseClassification?.vocationalSubjectCodes || []).join(', ')}
                  onChange={(e) =>
                    updateDraft((prev) => ({
                      ...prev,
                      courseClassification: {
                        ...prev.courseClassification,
                        vocationalSubjectCodes: splitCsvList(e.target.value, { upper: true })
                      }
                    }))
                  }
                  style={editorStyles.input}
                />
              </div>
              <div style={{ display: 'flex', alignItems: 'center', paddingTop: '18px' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 700, cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={draft.courseClassification?.allowAnyTwoLetterPrefix !== false}
                    onChange={(e) =>
                      updateDraft((prev) => ({
                        ...prev,
                        courseClassification: {
                          ...prev.courseClassification,
                          allowAnyTwoLetterPrefix: e.target.checked
                        }
                      }))
                    }
                  />
                  Allow any 2-letter prefix (e.g. NG, CU)
                </label>
              </div>
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>
              General Foundation Categories ({foundationCategories.length}) — Add, Rename or Remove
            </h4>
            <p style={{ margin: '0 0 10px 0', fontSize: '11.5px', color: 'var(--muted)' }}>
              Add university-specific baskets such as <code>GE</code>, <code>IDC</code>, <code>AECC</code>, or <code>MIL</code>. Leave <em>Cr/Course</em> blank to inherit the default foundation credit weight.
            </p>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
              {foundationCategories.map((cat, idx) => (
                <div
                  key={cat.code}
                  style={{
                    border: '1px solid var(--line)',
                    borderRadius: '10px',
                    backgroundColor: 'var(--bg)',
                    padding: '9px 11px',
                    display: 'grid',
                    gridTemplateColumns: '85px 1.3fr 100px 100px 1.1fr auto',
                    gap: '8px',
                    alignItems: 'end'
                  }}
                >
                  <div>
                    <label style={editorStyles.fieldLabel}>Code</label>
                    <input type="text" value={cat.code} disabled style={{ ...editorStyles.input, fontWeight: 800, opacity: 0.85 }} />
                  </div>
                  <div>
                    <label style={editorStyles.fieldLabel}>Full Name / Label</label>
                    <input
                      type="text"
                      value={cat.label}
                      onChange={(e) => updateFoundationCat(idx, 'label', e.target.value)}
                      style={editorStyles.input}
                    />
                  </div>
                  <div>
                    <label style={editorStyles.fieldLabel}>Min Credits</label>
                    <input
                      type="number"
                      value={cat.minCredits}
                      onChange={(e) => updateFoundationCat(idx, 'minCredits', e.target.value)}
                      style={editorStyles.input}
                    />
                  </div>
                  <div>
                    <label style={editorStyles.fieldLabel}>Cr / Course</label>
                    <input
                      type="number"
                      step={0.5}
                      placeholder={`${draft.baseRules?.FOUNDATION_COURSE_CREDITS ?? 3}`}
                      value={cat.courseCredits ?? ''}
                      onChange={(e) =>
                        updateFoundationCat(idx, 'courseCredits', e.target.value === '' ? null : Number(e.target.value))
                      }
                      style={editorStyles.input}
                    />
                  </div>
                  <div>
                    <label style={editorStyles.fieldLabel}>Aliases (comma-sep.)</label>
                    <input
                      type="text"
                      placeholder="e.g. AECC"
                      value={(cat.aliases || []).join(', ')}
                      onChange={(e) => updateFoundationCat(idx, 'aliases', splitCsvList(e.target.value, { upper: true }))}
                      style={editorStyles.input}
                    />
                  </div>
                  <button
                    type="button"
                    onClick={() => removeFoundationCat(idx)}
                    title={`Remove ${cat.code}`}
                    style={{ ...editorStyles.btn, padding: '6px', color: '#dc2626' }}
                  >
                    <Trash2 size={13} />
                  </button>
                </div>
              ))}
            </div>

            <div style={{ marginTop: '12px', paddingTop: '12px', borderTop: '1px dashed var(--line)' }}>
              <div style={{ fontSize: '12px', fontWeight: 700, marginBottom: '8px' }}>+ Add Foundation Category</div>
              <div style={{ display: 'grid', gridTemplateColumns: '95px 1.3fr 100px 100px 1.1fr auto', gap: '8px', alignItems: 'end' }}>
                <div>
                  <label style={editorStyles.fieldLabel}>Code</label>
                  <input type="text" placeholder="e.g. GE" value={newCatCode} onChange={(e) => setNewCatCode(e.target.value)} style={editorStyles.input} />
                </div>
                <div>
                  <label style={editorStyles.fieldLabel}>Label</label>
                  <input type="text" placeholder="Generic Elective" value={newCatLabel} onChange={(e) => setNewCatLabel(e.target.value)} style={editorStyles.input} />
                </div>
                <div>
                  <label style={editorStyles.fieldLabel}>Min Cr</label>
                  <input type="number" value={newCatMinCredits} onChange={(e) => setNewCatMinCredits(e.target.value)} style={editorStyles.input} />
                </div>
                <div>
                  <label style={editorStyles.fieldLabel}>Cr / Course</label>
                  <input type="number" step={0.5} placeholder="Default" value={newCatCourseCredits} onChange={(e) => setNewCatCourseCredits(e.target.value)} style={editorStyles.input} />
                </div>
                <div>
                  <label style={editorStyles.fieldLabel}>Aliases</label>
                  <input type="text" placeholder="e.g. OEC" value={newCatAliases} onChange={(e) => setNewCatAliases(e.target.value)} style={editorStyles.input} />
                </div>
                <button type="button" style={editorStyles.primaryBtn} onClick={handleAddFoundationCat}>
                  <Plus size={13} /> Add
                </button>
              </div>
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>Internship / OJT Detection Rules</h4>
            <div style={editorStyles.fieldGrid}>
              <div>
                <label style={editorStyles.fieldLabel}>Code Keywords (comma-separated)</label>
                <input
                  type="text"
                  value={(draft.courseClassification?.internship?.codeKeywords || []).join(', ')}
                  onChange={(e) =>
                    updateDraft((prev) => ({
                      ...prev,
                      courseClassification: {
                        ...prev.courseClassification,
                        internship: {
                          ...prev.courseClassification.internship,
                          codeKeywords: splitCsvList(e.target.value, { upper: true })
                        }
                      }
                    }))
                  }
                  style={editorStyles.input}
                />
              </div>
              <div>
                <label style={editorStyles.fieldLabel}>Title Keywords (comma-separated)</label>
                <input
                  type="text"
                  value={(draft.courseClassification?.internship?.titleKeywords || []).join(', ')}
                  onChange={(e) =>
                    updateDraft((prev) => ({
                      ...prev,
                      courseClassification: {
                        ...prev.courseClassification,
                        internship: {
                          ...prev.courseClassification.internship,
                          titleKeywords: splitCsvList(e.target.value, { upper: true })
                        }
                      }
                    }))
                  }
                  style={editorStyles.input}
                />
              </div>
              <div>
                <label style={editorStyles.fieldLabel}>Due By Semester (0 = Any)</label>
                <input
                  type="number"
                  min={0}
                  max={10}
                  value={draft.baseRules?.INTERNSHIP_DUE_BY_SEMESTER ?? draft.courseClassification?.internship?.dueBySemester ?? 5}
                  onChange={(e) => {
                    const nextSem = Math.max(0, Math.min(10, Math.round(Number(e.target.value) || 0)));
                    updateDraft((prev) => ({
                      ...prev,
                      courseClassification: {
                        ...prev.courseClassification,
                        internship: {
                          ...prev.courseClassification.internship,
                          dueBySemester: nextSem
                        }
                      },
                      baseRules: {
                        ...prev.baseRules,
                        INTERNSHIP_DUE_BY_SEMESTER: nextSem
                      }
                    }));
                  }}
                  style={editorStyles.input}
                />
              </div>
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>Live Course Code Parser Tester</h4>
            <div style={{ display: 'grid', gridTemplateColumns: 'minmax(180px, 1fr) minmax(200px, 1.4fr)', gap: '8px' }}>
              <input
                type="text"
                value={testCourseCode}
                onChange={(e) => setTestCourseCode(e.target.value)}
                placeholder="Paste any course code (e.g. KU1DSCBOT101)"
                style={{ ...editorStyles.input, fontFamily: 'monospace', fontWeight: 700 }}
              />
              <input
                type="text"
                value={testCourseTitle}
                onChange={(e) => setTestCourseTitle(e.target.value)}
                placeholder="Optional course title (for keyword matching)"
                style={editorStyles.input}
              />
            </div>
            {(() => {
              const parsed = classifyFyugpCourse(
                { courseCode: testCourseCode, courseName: testCourseTitle, programTermName: '' },
                subjectCodeMap,
                draft
              );
              return (
                <div style={{ marginTop: '9px', display: 'flex', flexWrap: 'wrap', gap: '7px', alignItems: 'center', fontSize: '12px' }}>
                  <span style={{ padding: '3px 9px', borderRadius: '999px', backgroundColor: 'var(--bg)', border: '1px solid var(--line)' }}>
                    Category: <strong style={{ color: 'var(--ink)' }}>{parsed.category || 'Unknown'}</strong>
                  </span>
                  <span style={{ padding: '3px 9px', borderRadius: '999px', backgroundColor: 'var(--bg)', border: '1px solid var(--line)' }}>
                    Subject: <strong style={{ color: 'var(--ink)' }}>{parsed.subjectLabel || parsed.subjectCode || '-'}</strong>
                  </span>
                  <span style={{ padding: '3px 9px', borderRadius: '999px', backgroundColor: 'var(--bg)', border: '1px solid var(--line)' }}>
                    Sem: <strong>{parsed.semester || '-'}</strong> · Level: <strong>{parsed.level || '-'}</strong> · Cr: <strong>{parsed.credits}</strong>
                  </span>
                  <span style={{ padding: '3px 9px', borderRadius: '999px', backgroundColor: parsed.isInternship ? 'var(--warning-soft)' : parsed.isFoundation ? 'var(--info-soft)' : 'var(--indigo-soft)', fontWeight: 800, color: parsed.isInternship ? 'var(--warning-ink)' : parsed.isFoundation ? 'var(--info-ink)' : 'var(--indigo-ink)' }}>
                    {parsed.isInternship ? 'Internship / OJT' : parsed.isFoundation ? 'Foundation' : 'Discipline'}
                  </span>
                  {parsed.isProject && (
                    <span style={{ padding: '3px 9px', borderRadius: '999px', backgroundColor: 'rgba(124, 58, 237, 0.14)', color: '#6d28d9', fontWeight: 700 }}>Project</span>
                  )}
                  {parsed.isVocational && (
                    <span style={{ padding: '3px 9px', borderRadius: '999px', backgroundColor: 'var(--teal-soft)', color: 'var(--teal-ink)', fontWeight: 700 }}>Vocational</span>
                  )}
                </div>
              );
            })()}
          </div>
        </div>
      )}

      {/* Tab 3: Mandatory Course Rules (NOT Fixed to MDC!) */}
      {activeTab === 'mandatory' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
          {renderScopeBar()}
          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>
              Mandatory Course Conditions ({mandatoryCourses.length}) — Works in ANY Category
            </h4>
            <p style={{ margin: '0 0 12px 0', fontSize: '11.5px', color: 'var(--muted)' }}>
              Mandatory courses are <strong>not fixed to MDC</strong>. You can require 0, 1, or multiple courses inside <code>VAC</code>, <code>AEC</code>, <code>SEC</code>, <code>DSC</code>, or <strong>ANY category</strong>, and exempt individual streams (e.g. SLL / Private) using the scope pills above.
            </p>

            {mandatoryCourses.length === 0 ? (
              <div style={{
                padding: '18px',
                textAlign: 'center',
                border: '1px dashed var(--line)',
                borderRadius: '10px',
                color: 'var(--muted)',
                fontSize: '12px'
              }}>
                No mandatory course rules configured for this university. Students will not be flagged for missing mandatory courses.
              </div>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
                {mandatoryCourses.map((rule, idx) => {
                  const isAnyCat = !Array.isArray(rule.allowedCategories) || rule.allowedCategories.length === 0;
                  const isExemptInScope = disabledMandatorySet.has(rule.id);
                  return (
                    <div
                      key={rule.id}
                      style={{
                        border: `1px solid ${rule.enabled && !isExemptInScope ? 'rgba(13, 148, 136, 0.35)' : 'var(--line)'}`,
                        backgroundColor: 'var(--bg)',
                        borderRadius: '10px',
                        padding: '12px',
                        display: 'flex',
                        flexDirection: 'column',
                        gap: '10px',
                        opacity: rule.enabled ? 1 : 0.65
                      }}
                    >
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap', flex: 1 }}>
                          <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', fontSize: '11.5px', fontWeight: 700, cursor: 'pointer' }}>
                            <input
                              type="checkbox"
                              checked={rule.enabled !== false}
                              onChange={(e) => updateMandatoryRule(idx, 'enabled', e.target.checked)}
                            />
                            Active
                          </label>
                          <input
                            type="text"
                            value={rule.name}
                            onChange={(e) => updateMandatoryRule(idx, 'name', e.target.value)}
                            style={{ ...editorStyles.input, maxWidth: '280px', fontWeight: 700, backgroundColor: 'var(--panel)' }}
                          />
                          <span style={{
                            padding: '2px 8px',
                            borderRadius: '999px',
                            fontSize: '10.5px',
                            fontWeight: 700,
                            backgroundColor: isExemptInScope ? 'rgba(100,116,139,0.15)' : 'rgba(13,148,136,0.14)',
                            color: isExemptInScope ? 'var(--muted)' : 'var(--teal-ink)'
                          }}>
                            {isExemptInScope
                              ? `Exempt (${ruleScope === 'BASE' ? 'All Streams' : ruleScope})`
                              : isAnyCat
                                ? 'ANY Category'
                                : rule.allowedCategories.join(', ')}
                          </span>
                        </div>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                          <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', fontSize: '11.5px', fontWeight: 700, color: isExemptInScope ? 'var(--warning-ink)' : 'var(--ink)', cursor: 'pointer' }}>
                            <input
                              type="checkbox"
                              checked={isExemptInScope}
                              onChange={(e) => toggleMandatoryExemptInScope(rule.id, e.target.checked)}
                            />
                            Exempt in {ruleScope === 'BASE' ? 'All Streams' : ruleScope}
                          </label>
                          <button
                            type="button"
                            onClick={() => removeMandatoryRule(idx)}
                            style={{ ...editorStyles.btn, padding: '5px', color: '#dc2626' }}
                            title="Delete mandatory rule"
                          >
                            <Trash2 size={13} />
                          </button>
                        </div>
                      </div>

                      {/* Allowed categories selector */}
                      <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px', alignItems: 'center', fontSize: '11.5px' }}>
                        <span style={{ fontWeight: 700, color: 'var(--muted)' }}>Allowed Categories:</span>
                        <label style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', fontWeight: isAnyCat ? 800 : 600, cursor: 'pointer' }}>
                          <input
                            type="checkbox"
                            checked={isAnyCat}
                            onChange={(e) => {
                              if (e.target.checked) updateMandatoryRule(idx, 'allowedCategories', []);
                              else updateMandatoryRule(idx, 'allowedCategories', foundationCategories[0] ? [foundationCategories[0].code] : []);
                            }}
                          />
                          ANY Category
                        </label>
                        {!isAnyCat && allSelectableCategories.map((catCode) => {
                          const checked = Array.isArray(rule.allowedCategories) && rule.allowedCategories.includes(catCode);
                          return (
                            <label
                              key={catCode}
                              style={{
                                display: 'inline-flex',
                                alignItems: 'center',
                                gap: '4px',
                                padding: '2px 7px',
                                borderRadius: '6px',
                                border: `1px solid ${checked ? 'var(--accent)' : 'var(--line)'}`,
                                backgroundColor: checked ? 'var(--accent-soft)' : 'var(--panel)',
                                fontWeight: checked ? 700 : 500,
                                cursor: 'pointer'
                              }}
                            >
                              <input
                                type="checkbox"
                                checked={checked}
                                onChange={() => toggleMandatoryRuleCategory(idx, catCode)}
                              />
                              {catCode}
                            </label>
                          );
                        })}
                      </div>

                      <div style={editorStyles.fieldGrid}>
                        <div>
                          <label style={editorStyles.fieldLabel}>Applies To Exit</label>
                          <select
                            value={rule.appliesToExit || 'exit3Yr'}
                            onChange={(e) => updateMandatoryRule(idx, 'appliesToExit', e.target.value)}
                            style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                          >
                            <option value="exit3Yr">3-Year Exit</option>
                            <option value="exit4Yr">4-Year Exit</option>
                            <option value="both">Both 3-Yr &amp; 4-Yr Exit</option>
                          </select>
                        </div>
                        <div>
                          <label style={editorStyles.fieldLabel}>Min Courses Required</label>
                          <input
                            type="number"
                            min={1}
                            max={20}
                            value={rule.minCourses ?? 1}
                            onChange={(e) => updateMandatoryRule(idx, 'minCourses', Math.max(1, Number(e.target.value) || 1))}
                            style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                          />
                        </div>
                        <div>
                          <label style={editorStyles.fieldLabel}>Subject-Code Match Semester (0 = Any)</label>
                          <input
                            type="number"
                            min={0}
                            max={10}
                            value={rule.targetSemester ?? 0}
                            onChange={(e) => updateMandatoryRule(idx, 'targetSemester', Math.max(0, Number(e.target.value) || 0))}
                            style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                          />
                        </div>
                        <div>
                          <label style={editorStyles.fieldLabel}>Clause / Reference Label</label>
                          <input
                            type="text"
                            placeholder="e.g. Cl. 3.21 / NEP VAC"
                            value={rule.clauseLabel || ''}
                            onChange={(e) => updateMandatoryRule(idx, 'clauseLabel', e.target.value)}
                            style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                          />
                        </div>
                      </div>

                      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '8px' }}>
                        <div>
                          <label style={editorStyles.fieldLabel}>Title Keywords (comma-separated)</label>
                          <textarea
                            rows={2}
                            value={(rule.titleKeywords || []).join(', ')}
                            onChange={(e) => updateMandatoryRule(idx, 'titleKeywords', splitCsvList(e.target.value, { upper: false }))}
                            style={{ ...editorStyles.input, backgroundColor: 'var(--panel)', resize: 'vertical' }}
                          />
                        </div>
                        <div>
                          <label style={editorStyles.fieldLabel}>Subject Codes (optional, comma-sep.)</label>
                          <textarea
                            rows={2}
                            placeholder="e.g. MAL, ENG, ENV"
                            value={(rule.subjectCodes || []).join(', ')}
                            onChange={(e) => updateMandatoryRule(idx, 'subjectCodes', splitCsvList(e.target.value, { upper: true }))}
                            style={{ ...editorStyles.input, backgroundColor: 'var(--panel)', resize: 'vertical' }}
                          />
                        </div>
                        <div>
                          <label style={editorStyles.fieldLabel}>Explicit Approved Course Codes (click tag to toggle verified / exception)</label>
                          <textarea
                            rows={2}
                            placeholder="e.g. KU3MDCMAL103, KU3MDCGEL201"
                            value={(rule.explicitCourseCodes || []).join(', ')}
                            onChange={(e) => {
                              const nextCodes = splitCsvList(e.target.value, { upper: true });
                              const existingMeta = new Map(
                                (rule.explicitCourseCodeMeta || []).map((m) => [m.code, m])
                              );
                              const nextMeta = nextCodes.map(
                                (code) => existingMeta.get(code) || { code, sourceType: 'verified', note: '' }
                              );
                              updateDraft((prev) => ({
                                ...prev,
                                mandatoryCourses: (prev.mandatoryCourses || []).map((r, i) =>
                                  i === idx ? { ...r, explicitCourseCodes: nextCodes, explicitCourseCodeMeta: nextMeta } : r
                                )
                              }));
                            }}
                            style={{ ...editorStyles.input, backgroundColor: 'var(--panel)', resize: 'vertical' }}
                          />
                          {(rule.explicitCourseCodes || []).length > 0 && (
                            <div style={{ display: 'flex', flexWrap: 'wrap', gap: '4px', marginTop: '5px' }}>
                              {(rule.explicitCourseCodes || []).map((code) => {
                                const meta = (rule.explicitCourseCodeMeta || []).find((m) => m.code === code);
                                const isEx = meta?.sourceType === 'exception';
                                return (
                                  <button
                                    key={code}
                                    type="button"
                                    title={meta?.note || 'Click to toggle verified / exception'}
                                    onClick={() => {
                                      const nextType = isEx ? 'verified' : 'exception';
                                      updateDraft((prev) => ({
                                        ...prev,
                                        mandatoryCourses: (prev.mandatoryCourses || []).map((r, i) => {
                                          if (i !== idx) return r;
                                          const baseMeta = (r.explicitCourseCodes || []).map((c) => {
                                            const cur = (r.explicitCourseCodeMeta || []).find((m) => m.code === c);
                                            if (c !== code) return cur || { code: c, sourceType: 'verified', note: '' };
                                            return { code: c, sourceType: nextType, note: cur?.note || '' };
                                          });
                                          return { ...r, explicitCourseCodeMeta: baseMeta };
                                        })
                                      }));
                                    }}
                                    style={{
                                      border: `1px solid ${isEx ? 'rgba(245, 158, 11, 0.45)' : 'rgba(16, 185, 129, 0.4)'}`,
                                      backgroundColor: isEx ? 'rgba(245, 158, 11, 0.14)' : 'rgba(16, 185, 129, 0.12)',
                                      color: isEx ? 'var(--warning-ink)' : 'var(--success-ink)',
                                      borderRadius: '999px',
                                      padding: '1px 7px',
                                      fontSize: '10px',
                                      fontWeight: 700,
                                      cursor: 'pointer'
                                    }}
                                  >
                                    {code} · {isEx ? 'exception' : 'verified'}
                                  </button>
                                );
                              })}
                            </div>
                          )}
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}

            {/* Add new mandatory rule */}
            <div style={{ marginTop: '14px', paddingTop: '12px', borderTop: '1px dashed var(--line)' }}>
              <div style={{ fontSize: '12px', fontWeight: 700, marginBottom: '8px' }}>+ Add Mandatory Course Rule</div>
              <div style={{ display: 'grid', gridTemplateColumns: '1.3fr 1fr 1.2fr 1fr auto', gap: '8px', alignItems: 'end', marginBottom: '8px' }}>
                <div>
                  <label style={editorStyles.fieldLabel}>Rule Name</label>
                  <input
                    type="text"
                    placeholder="e.g. Environmental Studies"
                    value={newMandName}
                    onChange={(e) => setNewMandName(e.target.value)}
                    style={editorStyles.input}
                  />
                </div>
                <div>
                  <label style={editorStyles.fieldLabel}>Applies To</label>
                  <select value={newMandExit} onChange={(e) => setNewMandExit(e.target.value)} style={editorStyles.input}>
                    <option value="exit3Yr">3-Year Exit</option>
                    <option value="exit4Yr">4-Year Exit</option>
                    <option value="both">Both 3-Yr &amp; 4-Yr</option>
                  </select>
                </div>
                <div>
                  <label style={editorStyles.fieldLabel}>Title Keywords</label>
                  <input
                    type="text"
                    placeholder="e.g. ENVIRONMENTAL, EVS"
                    value={newMandKeywords}
                    onChange={(e) => setNewMandKeywords(e.target.value)}
                    style={editorStyles.input}
                  />
                </div>
                <div>
                  <label style={editorStyles.fieldLabel}>Clause / Ref</label>
                  <input
                    type="text"
                    placeholder="e.g. Reg. 5.2"
                    value={newMandClause}
                    onChange={(e) => setNewMandClause(e.target.value)}
                    style={editorStyles.input}
                  />
                </div>
                <button type="button" style={editorStyles.primaryBtn} onClick={handleAddMandatoryRule}>
                  <Plus size={13} /> Add Rule
                </button>
              </div>
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px', alignItems: 'center', fontSize: '11.5px' }}>
                <span style={{ fontWeight: 700, color: 'var(--muted)' }}>Target Category:</span>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', cursor: 'pointer', fontWeight: 700 }}>
                  <input type="checkbox" checked={newMandAnyCat} onChange={(e) => setNewMandAnyCat(e.target.checked)} />
                  ANY Category
                </label>
                {!newMandAnyCat && allSelectableCategories.map((c) => {
                  const checked = newMandCats.includes(c);
                  return (
                    <label key={c} style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', cursor: 'pointer' }}>
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() =>
                          setNewMandCats((prev) =>
                            prev.includes(c) ? prev.filter((x) => x !== c) : [...prev, c]
                          )
                        }
                      />
                      {c}
                    </label>
                  );
                })}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Semester-wise paper counts */}
      {activeTab === 'semesterPapers' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
          {renderScopeBar()}
          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>
              Papers Required per Semester — {isStreamScope ? `${ruleScope} only` : 'All Streams'}
            </h4>
            <p style={{ margin: '0 0 10px 0', fontSize: '11.5px', color: 'var(--muted)', lineHeight: 1.5 }}>
              Enter how many papers of each category a student must take in each semester: <code>2</code> = exactly 2,{' '}
              <code>1-2</code> = 1 or 2, <code>2+</code> = at least 2, <code>0</code> = none allowed. Blank = {isStreamScope
                ? <>use the Base Rules count shown in grey (enter <code>0+</code> for no limit in {ruleScope})</>
                : 'not checked'}.
              Only semesters in which a student has papers are checked.
            </p>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: '16px', marginBottom: '12px', fontSize: '12px', fontWeight: 700 }}>
              <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={semesterPaperRules.enabled !== false}
                  onChange={(e) => updateSemesterPaperOption('enabled', e.target.checked)}
                />
                Check semester paper counts
              </label>
              <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={semesterPaperRules.blocksExit === true}
                  onChange={(e) => updateSemesterPaperOption('blocksExit', e.target.checked)}
                />
                A mismatch blocks degree exit (all streams)
              </label>
              {canFillKannurPaperCounts && (
                <button type="button" style={{ ...editorStyles.btn, padding: '5px 10px' }} onClick={fillKannurPaperCounts}>
                  <CalendarDays size={13} /> Fill published Kannur FYUGP counts
                </button>
              )}
            </div>
            <div style={{ overflowX: 'auto' }}>
              <table style={{ borderCollapse: 'collapse', fontSize: '12px', minWidth: '100%' }}>
                <thead>
                  <tr>
                    <th style={{ padding: '5px 8px', textAlign: 'left', color: 'var(--muted)' }}>Semester</th>
                    {allSelectableCategories.map((catCode) => (
                      <th key={catCode} style={{ padding: '5px 4px', textAlign: 'center', color: 'var(--muted)' }}>{catCode}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {SEMESTER_PAPER_RULE_SEMESTERS.map((sem) => (
                    <tr key={sem} style={{ borderTop: '1px solid var(--line)' }}>
                      <td style={{ padding: '5px 8px', fontWeight: 700, whiteSpace: 'nowrap' }}>Sem {sem}</td>
                      {allSelectableCategories.map((catCode) => {
                        const grid = isStreamScope ? semesterPaperRules.streams?.[ruleScope] || {} : semesterPaperBase;
                        const value = grid[sem]?.[catCode] ?? '';
                        const invalid = value !== '' && !parsePaperCountRule(value);
                        return (
                          <td key={catCode} style={{ padding: '4px' }}>
                            <input
                              type="text"
                              maxLength={5}
                              value={value}
                              placeholder={isStreamScope ? semesterPaperBase[sem]?.[catCode] || '' : ''}
                              onChange={(e) => setSemesterPaperCount(sem, catCode, e.target.value)}
                              aria-label={`Semester ${sem} ${catCode} papers`}
                              aria-invalid={invalid}
                              title={invalid ? 'Use 2, 1-2, 2+ or 0' : undefined}
                              style={{
                                ...editorStyles.input,
                                minWidth: '52px',
                                padding: '6px 4px',
                                textAlign: 'center',
                                borderColor: invalid ? '#dc2626' : value !== '' ? 'var(--accent)' : 'var(--line)'
                              }}
                            />
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* Exceptions to semester-wise paper counts */}
      {activeTab === 'semesterPapers' && (
        <div style={{ ...editorStyles.card, display: 'flex', flexDirection: 'column', gap: '12px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
            <h4 style={{ ...editorStyles.sectionTitle, margin: 0, flex: 1 }}>Exceptions ({semesterPaperExceptions.length})</h4>
            {canFillKannurPaperCounts && !semesterPaperExceptions.some((ex) => ex.id === KANNUR_LANGUAGE_EXEMPTION.id) && (
              <button
                type="button"
                style={editorStyles.btn}
                title="Differently abled students: 1 AEC in Semesters 1 and 2, with the credits waived"
                onClick={() => addPaperException(KANNUR_LANGUAGE_EXEMPTION)}
              >
                <Plus size={13} /> Add Differently Abled Exemption
              </button>
            )}
            <button type="button" style={editorStyles.btn} onClick={() => addPaperException()}>
              <Plus size={13} /> Add Exception
            </button>
          </div>
          <p style={{ margin: 0, fontSize: '11.5px', color: 'var(--muted)', lineHeight: 1.5 }}>
            Let a group of students follow different counts, or skip the check. A student must match every condition you set.
            To allow one student any count, use <strong>PRN Permissions</strong> in the Student Course Aggregator instead.
          </p>
          {semesterPaperExceptions.map((ex) => {
            const toggle = (field, item) =>
              updatePaperException(ex.id, {
                [field]: ex[field].includes(item) ? ex[field].filter((x) => x !== item) : [...ex[field], item]
              });
            return (
              <div
                key={ex.id}
                style={{
                  border: '1px solid var(--line)',
                  borderRadius: '10px',
                  padding: '12px',
                  backgroundColor: 'var(--bg)',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: '10px',
                  opacity: ex.enabled !== false ? 1 : 0.65
                }}
              >
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                  <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', fontSize: '11.5px', fontWeight: 700, cursor: 'pointer' }}>
                    <input
                      type="checkbox"
                      checked={ex.enabled !== false}
                      onChange={(e) => updatePaperException(ex.id, { enabled: e.target.checked })}
                    />
                    Active
                  </label>
                  <input
                    type="text"
                    value={ex.name}
                    onChange={(e) => updatePaperException(ex.id, { name: e.target.value })}
                    aria-label="Exception name"
                    style={{ ...editorStyles.input, flex: '1 1 200px', width: 'auto', fontWeight: 700, backgroundColor: 'var(--panel)' }}
                  />
                  <input
                    type="text"
                    value={ex.clauseLabel}
                    onChange={(e) => updatePaperException(ex.id, { clauseLabel: e.target.value })}
                    placeholder="Clause / order reference (optional)"
                    aria-label="Exception clause or order reference"
                    style={{ ...editorStyles.input, flex: '1 1 200px', width: 'auto', backgroundColor: 'var(--panel)' }}
                  />
                  <button
                    type="button"
                    onClick={() => updateSemesterPaperOption('exceptions', semesterPaperExceptions.filter((x) => x.id !== ex.id))}
                    style={{ ...editorStyles.btn, padding: '5px', color: '#dc2626' }}
                    title="Delete exception"
                    aria-label={`Delete exception ${ex.name}`}
                  >
                    <Trash2 size={13} />
                  </button>
                </div>

                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(min(100%, 260px), 1fr))', gap: '12px' }}>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
                    <label style={editorStyles.fieldLabel}>
                      Student situation
                      <select
                        value={ex.situation}
                        onChange={(e) => updatePaperException(ex.id, { situation: e.target.value })}
                        style={{ ...editorStyles.input, marginTop: '4px', backgroundColor: 'var(--panel)' }}
                      >
                        {Object.entries(SEMESTER_PAPER_EXCEPTION_SITUATIONS).map(([key, label]) => (
                          <option key={key} value={key}>{label}</option>
                        ))}
                      </select>
                    </label>
                    <div>
                      <div style={editorStyles.fieldLabel}>Streams (none = All)</div>
                      <div style={{ display: 'flex', flexWrap: 'wrap', gap: '5px' }}>
                        {draft.streams.map((s) => (
                          <TogglePill key={s.id} label={s.id} active={ex.applyToStreams.includes(s.id)} onClick={() => toggle('applyToStreams', s.id)} />
                        ))}
                      </div>
                    </div>
                    <div>
                      <div style={editorStyles.fieldLabel}>Semesters (none = All)</div>
                      <div style={{ display: 'flex', flexWrap: 'wrap', gap: '5px' }}>
                        {SEMESTER_PAPER_RULE_SEMESTERS.map((sem) => (
                          <TogglePill key={sem} label={`S${sem}`} active={ex.applyToSemesters.includes(sem)} onClick={() => toggle('applyToSemesters', sem)} />
                        ))}
                      </div>
                    </div>
                  </div>
                  <SubjectTagPicker
                    label="Programme / major (none = All)"
                    codes={ex.programmeSubjectCodes}
                    onChange={(next) => updatePaperException(ex.id, { programmeSubjectCodes: next })}
                    subjectDirectory={subjectDirectory}
                    subjectCodeMap={subjectCodeMap}
                    placeholder="e.g. BOT"
                  />
                  <SubjectTagPicker
                    label="Admission year (none = All)"
                    codes={ex.admissionYears}
                    onChange={(next) => updatePaperException(ex.id, { admissionYears: next.filter((y) => /^20\d{2}$/.test(y)) })}
                    placeholder="e.g. 2024"
                  />
                </div>

                <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: '8px' }}>
                  <span style={{ ...editorStyles.fieldLabel, marginBottom: 0 }}>These students:</span>
                  <TogglePill label="Are not checked" active={ex.effect !== 'counts'} onClick={() => updatePaperException(ex.id, { effect: 'exempt' })} />
                  <TogglePill label="Follow different counts" active={ex.effect === 'counts'} onClick={() => updatePaperException(ex.id, { effect: 'counts' })} />
                </div>
                {ex.effect === 'counts' && (
                  <div>
                    <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                      {allSelectableCategories.map((catCode) => {
                        const value = ex.counts[catCode] ?? '';
                        const invalid = value !== '' && !parsePaperCountRule(value);
                        return (
                          <label key={catCode} style={{ fontSize: '11px', fontWeight: 700, color: 'var(--muted)', textAlign: 'center' }}>
                            {catCode}
                            <input
                              type="text"
                              maxLength={5}
                              value={value}
                              onChange={(e) => {
                                const counts = { ...ex.counts, [catCode]: e.target.value };
                                if (e.target.value.trim() === '') delete counts[catCode];
                                updatePaperException(ex.id, { counts });
                              }}
                              aria-label={`${ex.name} ${catCode} papers`}
                              aria-invalid={invalid}
                              style={{
                                ...editorStyles.input,
                                display: 'block',
                                width: '56px',
                                padding: '6px 4px',
                                textAlign: 'center',
                                borderColor: invalid ? '#dc2626' : value !== '' ? 'var(--accent)' : 'var(--line)'
                              }}
                            />
                          </label>
                        );
                      })}
                    </div>
                    <div style={{ fontSize: '10.5px', color: 'var(--muted)', marginTop: '5px' }}>
                      Blank categories keep the normal semester count.
                    </div>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '5px', marginTop: '8px', fontSize: '12px', fontWeight: 700 }}>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', cursor: 'pointer' }}>
                        <input
                          type="checkbox"
                          checked={ex.waiveCredits === true}
                          onChange={(e) => updatePaperException(ex.id, {
                            waiveCredits: e.target.checked,
                            waiveDegreeTotal: e.target.checked && ex.waiveDegreeTotal === true
                          })}
                        />
                        Waive the credits of foundation papers they need not take
                      </label>
                      {ex.waiveCredits && (
                        <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', marginLeft: '20px', cursor: 'pointer' }}>
                          <input
                            type="checkbox"
                            checked={ex.waiveDegreeTotal === true}
                            onChange={(e) => updatePaperException(ex.id, { waiveDegreeTotal: e.target.checked })}
                          />
                          Also lower the total credits needed for the degree ({getRuleValue('EXIT_3YR_MIN_CREDITS')} / {getRuleValue('EXIT_4YR_MIN_CREDITS')})
                        </label>
                      )}
                    </div>
                  </div>
                )}
                {ex.situation === 'prn_list' && (
                  <div style={{ fontSize: '11.5px', color: 'var(--muted)', lineHeight: 1.5 }}>
                    After saving, open <strong>PRN Permissions</strong> in the Student Course Aggregator, choose
                    {' '}<strong>Paper Count Exception: {ex.name}</strong> and add the PRNs (one or in bulk). They are stored encrypted, not in this rules profile.
                  </div>
                )}
                {!hasSemesterPaperExceptionCondition(ex) && (
                  <div style={{ fontSize: '11.5px', fontWeight: 700, color: 'var(--warning-ink)' }}>
                    Choose a situation, stream, programme or admission year so this doesn&apos;t apply to every student.
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}

      {/* Tab 4: Credits, Exits & Progression Gates */}
      {activeTab === 'credits' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
          {renderScopeBar()}
          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>3-Year &amp; 4-Year Exit Credit Targets &amp; Toggleable Gates</h4>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: '16px', marginBottom: '12px', padding: '9px 12px', borderRadius: '9px', backgroundColor: 'var(--bg)', border: '1px solid var(--line)' }}>
              {[
                { key: 'ENABLE_3YR_EXIT', label: 'Enable 3-Year UG Exit' },
                { key: 'ENABLE_4YR_EXIT', label: 'Enable 4-Year UG Exit' },
                { key: 'ENABLE_HONOURS_ENTRY', label: 'Enable 4th-Year Honours Gate' },
                { key: 'ENABLE_RESEARCH_ENTRY', label: 'Enable Honours w/ Research Gate' },
                { key: 'INTERNSHIP_REQUIRED', label: 'Internship Mandatory for Exit' }
              ].map((toggle) => (
                <label key={toggle.key} style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12px', fontWeight: 700, cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={getRuleValue(toggle.key) !== false}
                    onChange={(e) => setRuleValue(toggle.key, e.target.checked, { isBoolean: true })}
                  />
                  {toggle.label}
                  {isRuleOverridden(toggle.key) && <span style={{ color: '#0d9488', fontWeight: 800 }}>•</span>}
                </label>
              ))}
            </div>
            <div style={editorStyles.fieldGrid}>
              {renderNumberField('EXIT_3YR_MIN_CREDITS', '3-Yr Exit Min Credits')}
              {renderNumberField('EXIT_3YR_MAX_CREDITS', '3-Yr Exit Max Extra Credits')}
              {renderNumberField('EXIT_4YR_MIN_CREDITS', '4-Yr Exit Min Credits')}
              {renderNumberField('EXIT_4YR_SEM78_CREDITS', 'Sem 7–8 Min Credits')}
              {renderNumberField('EXIT_4YR_MAX_CREDITS', '4-Yr Exit Max Extra Credits')}
              {renderNumberField('MAX_YEARS_3YR', '3-Yr Degree: Max Years', { hint: 'Cl. 7.2: 6' })}
              {renderNumberField('MAX_YEARS_DURATION', '4-Yr Degree: Max Years', { hint: 'Cl. 7.2: 8' })}
              {renderNumberField('STANDARD_3YR_SEMESTERS', 'Standard 3-Yr Semesters (N)', { hint: 'Default 6 semesters' })}
              {renderNumberField('STANDARD_4YR_SEMESTERS', 'Standard 4-Yr Semesters (N)', { hint: 'Default 8 semesters' })}
              {renderNumberField('PASS_MIN_ESE_PERCENT', 'Pass Minimum: ESE %', { hint: 'Cl. 18.9.15: 30%, rounded up to a whole mark' })}
              {renderNumberField('PASS_MIN_TOTAL_PERCENT', 'Pass Minimum: CCA + ESE %', { hint: 'Cl. 18.9.15: 35%, rounded up to a whole mark' })}
              {renderNumberField('CGPA_DECIMALS', 'SGPA / CGPA Decimals', { hint: 'Cl. 22.4.2: 3' })}
              {renderNumberField('CGPA_SCALE', 'CGPA Scale', { step: 0.5, hint: 'e.g. 10 (India) or 4' })}
              {renderNumberField('FAST_TRACK_3YR_SEMESTERS', '3-Yr Fast-Track (N−1 Sem)', { hint: '5 for 6-sem track' })}
              {renderNumberField('FAST_TRACK_4YR_SEMESTERS', '4-Yr Fast-Track (N−1 Sem)', { hint: 'Cl. 7.3: 7 for 8-sem track' })}
              {renderNumberField('SLOW_PACE_3YR_MAX_SEMESTERS', '3-Yr Slow-Pace Max (Sem)', { hint: 'Cl. 7.4: 10' })}
              {renderNumberField('SLOW_PACE_4YR_MAX_SEMESTERS', '4-Yr Slow-Pace Max (Sem)', { hint: 'Cl. 7.4: 12' })}
              <div style={{ display: 'flex', alignItems: 'center', paddingTop: '18px' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 700, cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={getRuleValue('ALLOW_SLOW_PACE_BELOW_MIN') !== false}
                    onChange={(e) => setRuleValue('ALLOW_SLOW_PACE_BELOW_MIN', e.target.checked, { isBoolean: true })}
                  />
                  Allow Slow-Pace (&lt; Min Sem Cr)
                  {isRuleOverridden('ALLOW_SLOW_PACE_BELOW_MIN') && <span style={{ color: '#0d9488', fontWeight: 800 }}>•</span>}
                </label>
              </div>
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>4-Year Honours / Research Targets &amp; Semester / Grading Guardrails</h4>
            <div style={editorStyles.fieldGrid}>
              {renderNumberField('MAJOR_4YR_MIN_CREDITS', '4-Yr Major Min Credits')}
              {renderNumberField('MINOR_4YR_MIN_CREDITS', '4-Yr Minor Min Credits')}
              {renderNumberField('VOCATIONAL_MINOR_MIN_CREDITS', '3-Yr Vocational Minor Min Cr')}
              {renderNumberField('VOCATIONAL_MINOR_4YR_MIN_CREDITS', '4-Yr Vocational Minor Min Cr')}
              {renderNumberField('HONOURS_PROJECT_MIN_CREDITS', 'Honours/Research Project Min Cr')}
              {renderNumberField('MIN_SEMESTER_CREDITS', 'Min Semester Credit Floor', { hint: 'Cl. 11.4 / 24.2: 16 cr' })}
              {renderNumberField('MAX_SEMESTER_CREDITS', 'Max Semester Credits', { hint: 'Cl. 9.14 / 11.4: 30 cr, not for Double Major. 0 turns it off' })}
              {renderNumberField('CCA_THEORY_PERCENT', 'Theory CCA %', { hint: 'Default 30%' })}
              {renderNumberField('ESE_THEORY_PERCENT', 'Theory ESE %', { hint: 'Default 70%' })}
              {renderNumberField('CCA_PRACTICAL_PERCENT', 'Practical CCA %', { hint: 'Default 40%' })}
              {renderNumberField('ESE_PRACTICAL_PERCENT', 'Practical ESE %', { hint: 'Default 60%' })}
              <div style={{ display: 'flex', alignItems: 'center', paddingTop: '18px' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 700, cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={getRuleValue('REQUIRE_HONOURS_PROJECT_FOR_4YR') === true}
                    onChange={(e) => setRuleValue('REQUIRE_HONOURS_PROJECT_FOR_4YR', e.target.checked, { isBoolean: true })}
                  />
                  Require Project Cr for 4-Yr Exit
                  {isRuleOverridden('REQUIRE_HONOURS_PROJECT_FOR_4YR') && <span style={{ color: '#0d9488', fontWeight: 800 }}>•</span>}
                </label>
              </div>
              <div style={{ display: 'flex', alignItems: 'center', paddingTop: '18px' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 700, cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={getRuleValue('CCA_IMPROVEMENT_ALLOWED') === true}
                    onChange={(e) => setRuleValue('CCA_IMPROVEMENT_ALLOWED', e.target.checked, { isBoolean: true })}
                  />
                  CCA Improvement Allowed
                  {isRuleOverridden('CCA_IMPROVEMENT_ALLOWED') && <span style={{ color: '#0d9488', fontWeight: 800 }}>•</span>}
                </label>
              </div>
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>Default Course Credit Weights &amp; Internship</h4>
            <div style={editorStyles.fieldGrid}>
              {renderNumberField('FOUNDATION_COURSE_CREDITS', 'Default Foundation Cr / Course', { step: 0.5 })}
              {renderNumberField('DISCIPLINE_COURSE_CREDITS', 'Discipline Cr / Course', { step: 0.5 })}
              {renderNumberField('INTERNSHIP_CREDITS', 'Internship Credits')}
              {renderNumberField('INTERNSHIP_MAX_MARKS', 'Internship Max Marks')}
              {renderNumberField('INTERNSHIP_DUE_BY_SEMESTER', 'Internship Due By Semester', { hint: '0 = Any semester (override per stream!)' })}
              <div style={{ display: 'flex', alignItems: 'center', paddingTop: '18px' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '7px', fontSize: '12px', fontWeight: 700, cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={getRuleValue('INTERNSHIP_DEADLINE_STRICT') === true}
                    onChange={(e) => setRuleValue('INTERNSHIP_DEADLINE_STRICT', e.target.checked, { isBoolean: true })}
                  />
                  Enforce Strict Semester Deadline
                  {isRuleOverridden('INTERNSHIP_DEADLINE_STRICT') && <span style={{ color: '#0d9488', fontWeight: 800 }}>•</span>}
                </label>
              </div>
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>General Foundation Minimum Credits (Dynamic)</h4>
            <div style={editorStyles.fieldGrid}>
              {renderNumberField('FOUNDATION_TOTAL_CREDITS', 'Foundation Total Min Credits')}
              {foundationCategories.map((cat) => {
                const ov = isFoundationOverridden(cat.code);
                return (
                  <div key={cat.code}>
                    <label style={editorStyles.fieldLabel}>
                      {cat.code} Min Credits
                      {ov && <span style={{ color: '#0d9488', marginLeft: '5px', fontWeight: 800 }}>• Custom</span>}
                    </label>
                    <input
                      type="number"
                      value={getFoundationValue(cat.code)}
                      onChange={(e) => setFoundationValue(cat.code, e.target.value)}
                      style={{ ...editorStyles.input, borderColor: ov ? '#0d9488' : 'var(--line)' }}
                    />
                    <div style={{ fontSize: '10px', color: 'var(--muted)', marginTop: '2px' }}>{cat.label}</div>
                  </div>
                );
              })}
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>Honours &amp; Research Score Gate + Policy Notes</h4>
            <div style={editorStyles.fieldGrid}>
              {renderNumberField('RESEARCH_MIN_PERCENT', 'Min Cumulative % (Sem 1–6)', { step: 0.5 })}
              {renderNumberField('RESEARCH_MIN_CGPA', 'Min CGPA (Sem 1–6)', { step: 0.1 })}
              <div>
                <label style={editorStyles.fieldLabel}>Honours Gate Label</label>
                <input
                  type="text"
                  value={getRuleValue('HONOURS_RULE_LABEL') || ''}
                  onChange={(e) => setRuleValue('HONOURS_RULE_LABEL', e.target.value, { isText: true })}
                  style={editorStyles.input}
                />
              </div>
              <div>
                <label style={editorStyles.fieldLabel}>Double Major Rule Label</label>
                <input
                  type="text"
                  value={getRuleValue('DOUBLE_MAJOR_RULE_LABEL') || ''}
                  onChange={(e) => setRuleValue('DOUBLE_MAJOR_RULE_LABEL', e.target.value, { isText: true })}
                  style={editorStyles.input}
                />
              </div>
              <div>
                <label style={editorStyles.fieldLabel}>Research Score Rule Label</label>
                <input
                  type="text"
                  value={getRuleValue('RESEARCH_SCORE_RULE_LABEL') || ''}
                  onChange={(e) => setRuleValue('RESEARCH_SCORE_RULE_LABEL', e.target.value, { isText: true })}
                  style={editorStyles.input}
                />
              </div>
            </div>
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(260px, 1fr))', gap: '10px', marginTop: '10px' }}>
              <div>
                <label style={editorStyles.fieldLabel}>Research Dept Policy Note</label>
                <textarea
                  rows={2}
                  value={getRuleValue('RESEARCH_DEPT_NOTE') || ''}
                  onChange={(e) => setRuleValue('RESEARCH_DEPT_NOTE', e.target.value, { isText: true })}
                  style={{ ...editorStyles.input, resize: 'vertical' }}
                />
              </div>
              <div>
                <label style={editorStyles.fieldLabel}>Research Mentor Policy Note</label>
                <textarea
                  rows={2}
                  value={getRuleValue('RESEARCH_MENTOR_NOTE') || ''}
                  onChange={(e) => setRuleValue('RESEARCH_MENTOR_NOTE', e.target.value, { isText: true })}
                  style={{ ...editorStyles.input, resize: 'vertical' }}
                />
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Tab 5: Pathway Enable/Disable & Thresholds */}
      {activeTab === 'pathways' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
          {renderScopeBar()}
          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>Enabled Pathways &amp; Labels</h4>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
              {PATHWAY_KEYS.map((pwKey) => {
                const globallyEnabled = pathwayConfig[pwKey]?.enabled !== false;
                const enabledInScope = isStreamScope
                  ? globallyEnabled && !disabledPathwaySet.has(pwKey)
                  : globallyEnabled;
                return (
                  <div
                    key={pwKey}
                    style={{
                      display: 'grid',
                      gridTemplateColumns: 'auto 1fr',
                      gap: '10px',
                      alignItems: 'center',
                      padding: '8px 10px',
                      borderRadius: '8px',
                      border: '1px solid var(--line)',
                      backgroundColor: 'var(--bg)',
                      opacity: enabledInScope ? 1 : 0.6
                    }}
                  >
                    <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12px', fontWeight: 700, cursor: 'pointer', minWidth: '100px' }}>
                      <input
                        type="checkbox"
                        checked={enabledInScope}
                        disabled={isStreamScope && !globallyEnabled}
                        onChange={(e) => togglePathwayInScope(pwKey, e.target.checked)}
                      />
                      {enabledInScope ? 'Enabled' : 'Disabled'}
                    </label>
                    <input
                      type="text"
                      value={pathwayConfig[pwKey]?.label || DEFAULT_PATHWAY_CONFIG[pwKey].label}
                      disabled={isStreamScope}
                      onChange={(e) =>
                        updateDraft((prev) => ({
                          ...prev,
                          pathwayConfig: {
                            ...prev.pathwayConfig,
                            [pwKey]: {
                              ...(prev.pathwayConfig?.[pwKey] || DEFAULT_PATHWAY_CONFIG[pwKey]),
                              label: e.target.value
                            }
                          }
                        }))
                      }
                      style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                    />
                  </div>
                );
              })}
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>
              Custom University Pathways ({customPathways.length})
            </h4>
            <p style={{ margin: '0 0 10px 0', fontSize: '11.5px', color: 'var(--muted)' }}>
              Add university-specific pathways (e.g. <strong>Triple Main</strong>, <strong>Single Discipline Honours</strong>) and disable any built-in pathways above that don&apos;t apply.
            </p>
            {customPathways.length > 0 && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '10px', marginBottom: '12px' }}>
                {customPathways.map((cp, idx) => {
                  const enabledInScope = isStreamScope
                    ? cp.enabled !== false && !disabledPathwaySet.has(cp.id)
                    : cp.enabled !== false;
                  return (
                    <div
                      key={cp.id}
                      style={{
                        border: '1px solid var(--line)',
                        borderRadius: '10px',
                        padding: '10px 12px',
                        backgroundColor: 'var(--bg)',
                        opacity: enabledInScope ? 1 : 0.65,
                        display: 'flex',
                        flexDirection: 'column',
                        gap: '8px'
                      }}
                    >
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flex: 1, minWidth: '220px' }}>
                          <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', fontSize: '11.5px', fontWeight: 700, cursor: 'pointer' }}>
                            <input
                              type="checkbox"
                              checked={enabledInScope}
                              disabled={isStreamScope && cp.enabled === false}
                              onChange={(e) => {
                                if (isStreamScope) {
                                  togglePathwayInScope(cp.id, e.target.checked);
                                } else {
                                  updateDraft((prev) => ({
                                    ...prev,
                                    customPathways: (prev.customPathways || []).map((p, i) =>
                                      i === idx ? { ...p, enabled: e.target.checked } : p
                                    )
                                  }));
                                }
                              }}
                            />
                            {isStreamScope ? `Active in ${ruleScope}` : 'Enabled'}
                          </label>
                          <input
                            type="text"
                            disabled={isStreamScope}
                            value={cp.label}
                            onChange={(e) =>
                              updateDraft((prev) => ({
                                ...prev,
                                customPathways: (prev.customPathways || []).map((p, i) =>
                                  i === idx ? { ...p, label: e.target.value } : p
                                )
                              }))
                            }
                            style={{ ...editorStyles.input, maxWidth: '280px', fontWeight: 700, backgroundColor: 'var(--panel)' }}
                          />
                        </div>
                        {!isStreamScope && (
                          <button
                            type="button"
                            onClick={() =>
                              updateDraft((prev) => ({
                                ...prev,
                                customPathways: (prev.customPathways || []).filter((_, i) => i !== idx)
                              }))
                            }
                            style={{ ...editorStyles.btn, padding: '5px', color: '#dc2626' }}
                            title="Delete custom pathway"
                          >
                            <Trash2 size={13} />
                          </button>
                        )}
                      </div>
                      {!isStreamScope && (
                        <div style={editorStyles.fieldGrid}>
                          {[
                            { f: 'minDisciplineTotal', lbl: 'Min Total Disc. Cr' },
                            { f: 'minMajorACredits', lbl: '1st Subj Min Cr' },
                            { f: 'minMajorALevel300', lbl: '1st Subj L300+ Min' },
                            { f: 'minMajorBCredits', lbl: '2nd Subj Min Cr' },
                            { f: 'minThirdDiscCredits', lbl: '3rd Subj Min Cr' },
                            { f: 'minOtherDiscCredits', lbl: 'Other Subj Min Cr' },
                            { f: 'minDistinctDisciplines', lbl: 'Min Distinct Subjects' }
                          ].map(({ f, lbl }) => (
                            <div key={f}>
                              <label style={editorStyles.fieldLabel}>{lbl}</label>
                              <input
                                type="number"
                                min={f === 'minDistinctDisciplines' ? 1 : 0}
                                value={cp[f] ?? 0}
                                onChange={(e) =>
                                  updateDraft((prev) => ({
                                    ...prev,
                                    customPathways: (prev.customPathways || []).map((p, i) =>
                                      i === idx ? { ...p, [f]: Number(e.target.value) || 0 } : p
                                    )
                                  }))
                                }
                                style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                              />
                            </div>
                          ))}
                          <div style={{ display: 'flex', alignItems: 'center', paddingTop: '18px' }}>
                            <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '11.5px', fontWeight: 700, cursor: 'pointer' }}>
                              <input
                                type="checkbox"
                                checked={Boolean(cp.includeInternship)}
                                onChange={(e) =>
                                  updateDraft((prev) => ({
                                    ...prev,
                                    customPathways: (prev.customPathways || []).map((p, i) =>
                                      i === idx ? { ...p, includeInternship: e.target.checked } : p
                                    )
                                  }))
                                }
                              />
                              Include Internship in Total
                            </label>
                          </div>
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
            {!isStreamScope && (
              <div style={{ display: 'flex', gap: '8px', alignItems: 'end', flexWrap: 'wrap' }}>
                <div style={{ flex: '1 1 240px' }}>
                  <label style={editorStyles.fieldLabel}>New Custom Pathway Name</label>
                  <input
                    type="text"
                    placeholder="e.g. Triple Main (3 Equal Subjects)"
                    value={newCustomPwLabel}
                    onChange={(e) => setNewCustomPwLabel(e.target.value)}
                    style={editorStyles.input}
                  />
                </div>
                <button
                  type="button"
                  style={editorStyles.primaryBtn}
                  onClick={() => {
                    const label = newCustomPwLabel.trim();
                    if (!label) {
                      setStatus({ type: 'error', text: 'Enter a name for the custom pathway.' });
                      return;
                    }
                    const baseId = makeSlug(label) || 'custom_pathway';
                    let id = PATHWAY_KEYS.includes(baseId) ? `custom_${baseId}` : baseId;
                    let n = 2;
                    while (customPathways.some((p) => p.id === id) || PATHWAY_KEYS.includes(id)) {
                      id = `${baseId}_${n}`;
                      n += 1;
                    }
                    updateDraft((prev) => ({
                      ...prev,
                      customPathways: [
                        ...(prev.customPathways || []),
                        {
                          id,
                          label,
                          enabled: true,
                          minDisciplineTotal: 90,
                          includeInternship: false,
                          minMajorACredits: 30,
                          minMajorALevel300: 0,
                          minMajorBCredits: 30,
                          minThirdDiscCredits: 30,
                          minOtherDiscCredits: 0,
                          minDistinctDisciplines: 3,
                          roleStyle: 'multidisciplinary'
                        }
                      ]
                    }));
                    setNewCustomPwLabel('');
                    setStatus({ type: 'success', text: `Added custom pathway "${label}". Adjust credit rules and click "Save & Apply Rules".` });
                  }}
                >
                  <Plus size={13} /> Add Custom Pathway
                </button>
              </div>
            )}
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>Completed 3-Year Discipline Pathway Thresholds</h4>
            <div style={editorStyles.fieldGrid}>
              {renderNumberField('DISCIPLINE_3YR_MIN_CREDITS', 'Total Discipline Min Credits')}
              {renderNumberField('MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP', 'Multidisciplinary (+ Internship) Min')}
              {renderNumberField('MAJOR_MIN_CREDITS', 'Major Min Credits')}
              {renderNumberField('MAJOR_LEVEL_300_PLUS_MIN_COURSES', 'Major L300+ Min Courses')}
              {renderNumberField('SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS', 'Single Major Other Disciplines Cr')}
              {renderNumberField('MINOR_MIN_CREDITS', 'Minor Min Credits')}
              {renderNumberField('MULTI_DISC_EACH_MINOR_CREDITS', 'Multi-Discipline Each Minor Cr')}
              {renderNumberField('DOUBLE_MAJOR_B_MIN_CREDITS', 'Double Major B Min Credits', { hint: 'Cl. 14.4: 54. Counts DSC/DSE + MDC/SEC/VAC' })}
              {renderNumberField('DOUBLE_MAJOR_B_TABLE_CREDITS', 'Double Major B: Also Accept From', { hint: 'University course table: 53. Set to 54 to apply Cl. 14.4 strictly' })}
              {renderNumberField('DOUBLE_MAJOR_B_HONOURS_BRIDGE_CREDITS', 'Major B Honours Bridge Cr')}
            </div>
          </div>

          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>In-Progress Pathway Detection Thresholds (Sem 1–5)</h4>
            <p style={{ margin: '0 0 10px 0', fontSize: '11.5px', color: 'var(--muted)' }}>
              Controls how students who have not yet reached the completed discipline credit target are grouped into current in-progress pathways.
            </p>
            <div style={editorStyles.fieldGrid}>
              {renderNumberField('IN_PROGRESS_DOUBLE_MAJOR_MIN_B', 'Double Major: Min Major B Credits')}
              {renderNumberField('IN_PROGRESS_DOUBLE_MAJOR_RATIO_MIN_B', 'Double Major Ratio Check: Min B Cr')}
              {renderNumberField('IN_PROGRESS_DOUBLE_MAJOR_RATIO', 'Double Major Ratio (B / A)', { step: 0.05, hint: 'e.g. 0.7 = 70% of Major A' })}
              {renderNumberField('IN_PROGRESS_MULTI_DISC_MIN_EACH_MINOR', 'Major + Multi-Disc: Min Each Minor Cr')}
              {renderNumberField('IN_PROGRESS_MINOR_MIN_B', 'Major + Minor: Min Minor Credits')}
              {renderNumberField('MULTIDISC_TOP_SUBJECT_MAX_PERCENT', 'Multidisciplinary: Largest Subject Below %', { hint: 'Share of DSC/DSE credits, from Sem 5' })}
            </div>
          </div>
        </div>
      )}

      {activeTab === 'restrictions' && (() => {
        const autoRuleName =
          newRestrMode === 'mutual_group'
            ? (newRestrGroupMembers.length >= 2
              ? `Mutually Exclusive: ${newRestrGroupMembers.join(', ')}`
              : '')
            : (newRestrProgCodes.length > 0 && newRestrCourseCodes.length > 0
              ? `${newRestrProgCodes.join('/')} ${newRestrBidirectional ? '↔' : '→'} ${newRestrCourseCodes.join(', ')}`
              : '');

        const newPairPreview =
          newRestrMode === 'mutual_group'
            ? computeMutualPairList(newRestrGroupMembers)
            : computePairRulePreview(newRestrProgCodes, newRestrCourseCodes, newRestrBidirectional);

        const switchNewMode = (nextMode) => {
          if (nextMode === newRestrMode) return;
          if (nextMode === 'mutual_group') {
            // Carry over any already-picked subjects from Pair mode into Group mode
            const combined = Array.from(new Set([...newRestrProgCodes, ...newRestrCourseCodes]));
            if (combined.length > 0 && newRestrGroupMembers.length === 0) {
              setNewRestrGroupMembers(combined);
            }
            setNewRestrBidirectional(true);
          } else {
            // Carry over any already-picked subjects from Group mode into Pair mode
            if (newRestrGroupMembers.length > 0 && newRestrProgCodes.length === 0 && newRestrCourseCodes.length === 0) {
              setNewRestrProgCodes([newRestrGroupMembers[0]]);
              setNewRestrCourseCodes(newRestrGroupMembers.slice(1));
            }
          }
          setNewRestrMode(nextMode);
          setNewRestrFeedback(null);
        };

        const handleAddRestrictionRule = () => {
          const cleanName = (newRestrName.trim() || autoRuleName).trim();
          const cleanGroup = newRestrGroupMembers.filter(Boolean);
          const cleanProg = newRestrProgCodes.filter(Boolean);
          const cleanRestricted = newRestrCourseCodes.filter(Boolean);

          if (newRestrMode === 'mutual_group') {
            if (cleanGroup.length < 2) {
              setNewRestrFeedback({
                type: 'error',
                text: 'Add at least 2 subjects to create a Mutually Exclusive Group rule.'
              });
              return;
            }
          } else {
            if (cleanProg.length === 0) {
              setNewRestrFeedback({
                type: 'error',
                text: 'Add at least 1 Student Programme subject under step 1 (e.g. ENG).'
              });
              return;
            }
            if (cleanRestricted.length === 0) {
              setNewRestrFeedback({
                type: 'error',
                text: 'Add at least 1 Restricted Paper Subject under step 2 (e.g. FNG, HIN).'
              });
              return;
            }
          }

          if (!cleanName) {
            setNewRestrFeedback({ type: 'error', text: 'Provide a Rule Name.' });
            return;
          }

          const existingIds = new Set(courseRestrictionRules.map((r) => r.id));
          const baseId = makeSlug(cleanName) || 'restriction';
          let id = baseId;
          let n = 2;
          while (existingIds.has(id)) {
            id = `${baseId}_${n}`;
            n += 1;
          }

          updateDraft((prev) => ({
            ...prev,
            courseRestrictionRules: [
              ...(prev.courseRestrictionRules || []),
              {
                id,
                name: cleanName,
                enabled: true,
                mode: newRestrMode,
                programmeSubjectCodes: newRestrMode === 'pair' ? cleanProg : [],
                programmeNameKeywords: [],
                excludeProgrammeKeywords: [],
                restrictedCourseSubjectCodes: newRestrMode === 'pair' ? cleanRestricted : [],
                restrictedProgrammeNameKeywords: [],
                restrictedExcludeProgrammeKeywords: [],
                groupMembers: newRestrMode === 'mutual_group' ? cleanGroup : [],
                restrictedCourseCategories: [...newRestrCategories],
                excludeCourseCategories: [...newRestrExcludeCategories],
                applyToStreams: [...newRestrApplyStreams],
                applyToSemesters: [...newRestrApplySemesters].sort((a, b) => a - b),
                blocksExit: newRestrBlocksExit,
                bidirectional: newRestrMode === 'mutual_group' ? true : newRestrBidirectional,
                clauseLabel: newRestrClause.trim(),
                note: newRestrNote.trim()
              }
            ]
          }));

          setNewRestrName('');
          setNewRestrProgCodes([]);
          setNewRestrCourseCodes([]);
          setNewRestrGroupMembers([]);
          setNewRestrCategories([]);
          setNewRestrExcludeCategories(['AEC']);
          setNewRestrApplyStreams([]);
          setNewRestrApplySemesters([]);
          setNewRestrBlocksExit(false);
          setNewRestrBidirectional(true);
          setNewRestrClause('');
          setNewRestrNote('');
          setNewRestrFeedback({
            type: 'success',
            text: `Added "${cleanName}". Click "Save & Apply Rules" below to apply it across all students.`
          });
        };

        return (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
          {/* EXISTING RULES */}
          <div style={editorStyles.card}>
            <div style={{ marginBottom: '10px', display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', flexWrap: 'wrap', gap: '8px' }}>
              <div>
                <h4 style={{ ...editorStyles.sectionTitle, marginBottom: '2px' }}>
                  Active Programme–Course Restriction Rules ({courseRestrictionRules.length})
                </h4>
                <p style={{ margin: 0, fontSize: '12px', color: 'var(--muted)' }}>
                  Each rule blocks restricted subject combinations unless a student has an encrypted <strong>PRN Permission</strong>. Rules you delete are never auto-restored.
                </p>
              </div>
            </div>

            {courseRestrictionRules.length === 0 ? (
              <div style={{ padding: '18px', borderRadius: '9px', border: '1px dashed var(--line)', fontSize: '12.5px', color: 'var(--muted)', textAlign: 'center', backgroundColor: 'var(--bg)' }}>
                No programme–course restriction rules configured for this university profile yet. Use the builder below to add your first rule.
              </div>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
                {courseRestrictionRules.map((rule, idx) => {
                  const updateRule = (patch) => {
                    updateDraft((prev) => {
                      const next = [...(prev.courseRestrictionRules || [])];
                      next[idx] = { ...next[idx], ...patch };
                      return { ...prev, courseRestrictionRules: next };
                    });
                  };
                  const isGroup = rule.mode === 'mutual_group';
                  const toggleRuleListItem = (field, item) => {
                    const current = Array.isArray(rule[field]) ? rule[field] : [];
                    const exists = current.includes(item);
                    updateRule({
                      [field]: exists ? current.filter((x) => x !== item) : [...current, item]
                    });
                  };
                  const groupTokens = (rule.groupMembers || []).filter(Boolean);
                  const progTokens = (rule.programmeSubjectCodes || []).filter(Boolean);
                  const restrTokens = (rule.restrictedCourseSubjectCodes || []).filter(Boolean);
                  const pairPreview = isGroup
                    ? computeMutualPairList(groupTokens)
                    : computePairRulePreview(progTokens, restrTokens, rule.bidirectional !== false);
                  const exclCats = Array.isArray(rule.excludeCourseCategories) ? rule.excludeCourseCategories : [];
                  const onlyCats = Array.isArray(rule.restrictedCourseCategories) ? rule.restrictedCourseCategories : [];
                  const ruleStreams = Array.isArray(rule.applyToStreams) ? rule.applyToStreams : [];
                  const ruleSems = Array.isArray(rule.applyToSemesters) ? rule.applyToSemesters : [];

                  return (
                    <div
                      key={rule.id}
                      style={{
                        border: `1px solid ${rule.enabled !== false ? 'rgba(225, 29, 72, 0.30)' : 'var(--line)'}`,
                        borderRadius: '12px',
                        padding: '14px',
                        backgroundColor: 'var(--bg)',
                        display: 'flex',
                        flexDirection: 'column',
                        gap: '12px',
                        opacity: rule.enabled !== false ? 1 : 0.72
                      }}
                    >
                      {/* Rule Header */}
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flex: '1 1 260px' }}>
                          <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', cursor: 'pointer', fontSize: '12px', fontWeight: 700, whiteSpace: 'nowrap' }}>
                            <input
                              type="checkbox"
                              checked={rule.enabled !== false}
                              onChange={(e) => updateRule({ enabled: e.target.checked })}
                            />
                            On
                          </label>
                          <input
                            type="text"
                            value={rule.name}
                            onChange={(e) => updateRule({ name: e.target.value })}
                            style={{ ...editorStyles.input, fontWeight: 700, flex: 1, backgroundColor: 'var(--panel)' }}
                            aria-label="Restriction rule name"
                          />
                          <code style={{ fontSize: '10.5px', color: 'var(--muted)', whiteSpace: 'nowrap' }}>{rule.id}</code>
                        </div>
                        <button
                          type="button"
                          style={{ ...editorStyles.btn, color: 'var(--rose-ink)', borderColor: 'rgba(225, 29, 72, 0.35)' }}
                          onClick={() => updateDraft((prev) => ({
                            ...prev,
                            courseRestrictionRules: (prev.courseRestrictionRules || []).filter((_, i) => i !== idx)
                          }))}
                        >
                          <Trash2 size={13} /> Delete
                        </button>
                      </div>

                      {/* Mode & Direction Controls */}
                      <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px', alignItems: 'center' }}>
                        <span style={{ fontSize: '11px', fontWeight: 700, color: 'var(--muted)' }}>Rule Type:</span>
                        <button
                          type="button"
                          style={{ ...(isGroup ? editorStyles.btn : editorStyles.primaryBtn), padding: '5px 10px', fontSize: '11.5px' }}
                          onClick={() => {
                            if (!isGroup) return;
                            updateRule({
                              mode: 'pair',
                              programmeSubjectCodes: progTokens.length > 0 ? progTokens : groupTokens.slice(0, 1),
                              restrictedCourseSubjectCodes: restrTokens.length > 0 ? restrTokens : groupTokens.slice(1)
                            });
                          }}
                        >
                          Programme → Restricted Papers
                        </button>
                        <button
                          type="button"
                          style={{ ...(isGroup ? editorStyles.primaryBtn : editorStyles.btn), padding: '5px 10px', fontSize: '11.5px' }}
                          onClick={() => {
                            if (isGroup) return;
                            const seeded =
                              groupTokens.length > 0
                                ? groupTokens
                                : Array.from(new Set([...progTokens, ...restrTokens]));
                            updateRule({ mode: 'mutual_group', groupMembers: seeded, bidirectional: true });
                          }}
                        >
                          Mutually Exclusive Group
                        </button>

                        {!isGroup && (
                          <div style={{ display: 'inline-flex', gap: '4px', marginLeft: 'auto', flexWrap: 'wrap' }}>
                            <TogglePill
                              active={rule.bidirectional !== false}
                              label="↔ Both Ways"
                              onClick={() => updateRule({ bidirectional: true })}
                              tone="rose"
                            />
                            <TogglePill
                              active={rule.bidirectional === false}
                              label="→ One-Way Only"
                              onClick={() => updateRule({ bidirectional: false })}
                              tone="amber"
                            />
                          </div>
                        )}
                      </div>

                      {/* Subject Pickers */}
                      {isGroup ? (
                        <SubjectTagPicker
                          label="Mutually Exclusive Subjects (Pick 2 or more)"
                          helperText="Every subject in this list is blocked from taking papers of every other subject in this list (both ways). Use / to group alias codes like FNG/FEN."
                          codes={groupTokens}
                          onChange={(next) => updateRule({ groupMembers: next })}
                          subjectDirectory={subjectDirectory}
                          subjectCodeMap={subjectCodeMap}
                          allowAliases
                          tone="rose"
                          placeholder="Type code(s), e.g. FNG/FEN, HIN"
                        />
                      ) : (
                        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(min(100%, 280px), 1fr))', gap: '12px' }}>
                          <SubjectTagPicker
                            label="1. Student Programme(s)"
                            helperText="Students admitted to these programme codes (e.g. ENG)."
                            codes={progTokens}
                            onChange={(next) => updateRule({ programmeSubjectCodes: next })}
                            subjectDirectory={subjectDirectory}
                            subjectCodeMap={subjectCodeMap}
                            tone="accent"
                            placeholder="e.g. ENG"
                          />
                          <SubjectTagPicker
                            label="2. Restricted Paper Subject(s) — Multiple Allowed"
                            helperText="Students above cannot take papers from any of these subjects."
                            codes={restrTokens}
                            onChange={(next) => updateRule({ restrictedCourseSubjectCodes: next })}
                            subjectDirectory={subjectDirectory}
                            subjectCodeMap={subjectCodeMap}
                            tone="rose"
                            placeholder="e.g. FNG, FEN, HIN"
                          />
                        </div>
                      )}

                      {/* Live Blocked Pairs Summary */}
                      {pairPreview.length > 0 && (
                        <div style={{
                          padding: '7px 10px',
                          borderRadius: '8px',
                          backgroundColor: 'var(--rose-soft)',
                          border: '1px solid rgba(225, 29, 72, 0.25)',
                          color: 'var(--rose-ink)',
                          fontSize: '11.5px',
                          fontWeight: 700,
                          lineHeight: 1.45
                        }}>
                          Blocked pairs ({pairPreview.length}): {pairPreview.join('  ·  ')}
                          {exclCats.length > 0 && (
                            <span style={{ color: 'var(--muted)', fontWeight: 600 }}> · Excluding: {exclCats.join(', ')}</span>
                          )}
                          {rule.blocksExit && (
                            <span style={{ marginLeft: '8px', padding: '1px 6px', borderRadius: '999px', backgroundColor: '#e11d48', color: '#ffffff', fontSize: '10px' }}>
                              Blocks Exit
                            </span>
                          )}
                        </div>
                      )}

                      {/* Category & Scope Pills */}
                      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(min(100%, 240px), 1fr))', gap: '10px', padding: '10px 12px', borderRadius: '9px', border: '1px solid var(--line)', backgroundColor: 'var(--panel)' }}>
                        <div>
                          <div style={editorStyles.fieldLabel}>Exclude Categories (ignored)</div>
                          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '5px' }}>
                            {foundationCategories.map((fc) => (
                              <TogglePill
                                key={fc.code}
                                active={exclCats.includes(fc.code)}
                                label={fc.code}
                                onClick={() => toggleRuleListItem('excludeCourseCategories', fc.code)}
                                tone="amber"
                              />
                            ))}
                          </div>
                        </div>
                        <div>
                          <div style={editorStyles.fieldLabel}>Restrict Only Categories (none = all non-excluded)</div>
                          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '5px' }}>
                            {allSelectableCategories.map((cat) => (
                              <TogglePill
                                key={cat}
                                active={onlyCats.includes(cat)}
                                label={cat}
                                onClick={() => toggleRuleListItem('restrictedCourseCategories', cat)}
                              />
                            ))}
                          </div>
                        </div>
                        <div>
                          <div style={editorStyles.fieldLabel}>Applicable Streams (none = All)</div>
                          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '5px' }}>
                            {(draft.streams || []).map((s) => (
                              <TogglePill
                                key={s.id}
                                active={ruleStreams.includes(s.id)}
                                label={s.id}
                                onClick={() => toggleRuleListItem('applyToStreams', s.id)}
                              />
                            ))}
                          </div>
                        </div>
                        <div>
                          <div style={editorStyles.fieldLabel}>Applicable Semesters (none = All)</div>
                          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '4px' }}>
                            {[1, 2, 3, 4, 5, 6, 7, 8].map((sem) => (
                              <TogglePill
                                key={sem}
                                active={ruleSems.includes(sem)}
                                label={`S${sem}`}
                                onClick={() => toggleRuleListItem('applyToSemesters', sem)}
                              />
                            ))}
                          </div>
                        </div>
                      </div>

                      <div style={{ display: 'flex', flexWrap: 'wrap', gap: '10px', alignItems: 'flex-end' }}>
                        <div style={{ flex: '1 1 200px' }}>
                          <div style={editorStyles.fieldLabel}>Clause / Regulation Label</div>
                          <input
                            type="text"
                            value={rule.clauseLabel || ''}
                            onChange={(e) => updateRule({ clauseLabel: e.target.value })}
                            style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                            placeholder="Optional clause ref"
                          />
                        </div>
                        <div style={{ flex: '2 1 260px' }}>
                          <div style={editorStyles.fieldLabel}>Explanation / Note</div>
                          <input
                            type="text"
                            value={rule.note || ''}
                            onChange={(e) => updateRule({ note: e.target.value })}
                            style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                            placeholder="Shown in student alert banners"
                          />
                        </div>
                        <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '11.5px', fontWeight: 700, cursor: 'pointer', paddingBottom: '7px', color: rule.blocksExit ? 'var(--rose-ink)' : 'var(--ink)' }}>
                          <input
                            type="checkbox"
                            checked={Boolean(rule.blocksExit)}
                            onChange={(e) => updateRule({ blocksExit: e.target.checked })}
                          />
                          Block Exit unless Permitted
                        </label>
                      </div>

                      {!isGroup && (
                        <details style={{ fontSize: '11.5px', color: 'var(--muted)' }}>
                          <summary style={{ cursor: 'pointer', fontWeight: 700, color: 'var(--muted)' }}>
                            Advanced Name Keywords (optional fallback when seat numbers lack subject codes)
                          </summary>
                          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(210px, 1fr))', gap: '10px', marginTop: '8px' }}>
                            <div>
                              <div style={editorStyles.fieldLabel}>Programme Name Keywords</div>
                              <input
                                type="text"
                                value={(rule.programmeNameKeywords || []).join(', ')}
                                onChange={(e) => updateRule({ programmeNameKeywords: splitCsvList(e.target.value, { upper: true }) })}
                                style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                                placeholder="Auto-resolved from Subject Master"
                              />
                            </div>
                            <div>
                              <div style={editorStyles.fieldLabel}>Programme Exclude Keywords</div>
                              <input
                                type="text"
                                value={(rule.excludeProgrammeKeywords || []).join(', ')}
                                onChange={(e) => updateRule({ excludeProgrammeKeywords: splitCsvList(e.target.value, { upper: true }) })}
                                style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                                placeholder="Auto-excluded if overlapping"
                              />
                            </div>
                            <div>
                              <div style={editorStyles.fieldLabel}>Restricted Name Keywords</div>
                              <input
                                type="text"
                                value={(rule.restrictedProgrammeNameKeywords || []).join(', ')}
                                onChange={(e) => updateRule({ restrictedProgrammeNameKeywords: splitCsvList(e.target.value, { upper: true }) })}
                                style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                                placeholder="Auto-resolved from Subject Master"
                              />
                            </div>
                            <div>
                              <div style={editorStyles.fieldLabel}>Restricted Exclude Keywords</div>
                              <input
                                type="text"
                                value={(rule.restrictedExcludeProgrammeKeywords || []).join(', ')}
                                onChange={(e) => updateRule({ restrictedExcludeProgrammeKeywords: splitCsvList(e.target.value, { upper: true }) })}
                                style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                                placeholder="Auto-excluded if overlapping"
                              />
                            </div>
                          </div>
                        </details>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </div>

          {/* ADD NEW RULE BUILDER */}
          <div style={{ ...editorStyles.card, border: '1.5px solid var(--accent)' }}>
            <div style={{ marginBottom: '12px' }}>
              <h4 style={{ ...editorStyles.sectionTitle, marginBottom: '3px', display: 'flex', alignItems: 'center', gap: '6px' }}>
                <Plus size={15} color="var(--accent)" /> Add New Programme–Course Restriction Rule
              </h4>
              <p style={{ margin: 0, fontSize: '12px', color: 'var(--muted)' }}>
                Pick your rule type, add as many subjects as you need using the dropdown or typing codes, preview the exact blocked pairs, then click <strong>Add Restriction Rule</strong>.
              </p>
            </div>

            {/* Two Clear Mode Selector Cards */}
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(min(100%, 260px), 1fr))', gap: '10px', marginBottom: '14px' }}>
              <button
                type="button"
                onClick={() => switchNewMode('pair')}
                style={{
                  textAlign: 'left',
                  padding: '11px 13px',
                  borderRadius: '10px',
                  cursor: 'pointer',
                  border: `1.5px solid ${newRestrMode === 'pair' ? 'var(--accent)' : 'var(--line)'}`,
                  backgroundColor: newRestrMode === 'pair' ? 'var(--accent-soft)' : 'var(--bg)',
                  color: 'var(--ink)',
                  boxShadow: 'none'
                }}
              >
                <div style={{ fontSize: '12.5px', fontWeight: 800, color: newRestrMode === 'pair' ? 'var(--accent-glow, var(--accent))' : 'var(--ink)', marginBottom: '3px' }}>
                  Programme → Restricted Papers
                </div>
                <div style={{ fontSize: '11px', color: 'var(--muted)', lineHeight: 1.4, fontWeight: 500 }}>
                  Students in chosen programme(s) cannot take papers from chosen restricted subject(s). Supports One-Way or Both-Ways.
                </div>
              </button>

              <button
                type="button"
                onClick={() => switchNewMode('mutual_group')}
                style={{
                  textAlign: 'left',
                  padding: '11px 13px',
                  borderRadius: '10px',
                  cursor: 'pointer',
                  border: `1.5px solid ${newRestrMode === 'mutual_group' ? '#e11d48' : 'var(--line)'}`,
                  backgroundColor: newRestrMode === 'mutual_group' ? 'var(--rose-soft)' : 'var(--bg)',
                  color: 'var(--ink)',
                  boxShadow: 'none'
                }}
              >
                <div style={{ fontSize: '12.5px', fontWeight: 800, color: newRestrMode === 'mutual_group' ? 'var(--rose-ink)' : 'var(--ink)', marginBottom: '3px' }}>
                  Mutually Exclusive Group (Multi-Subject)
                </div>
                <div style={{ fontSize: '11px', color: 'var(--muted)', lineHeight: 1.4, fontWeight: 500 }}>
                  Pick 2+ subjects — no subject in the group can take papers from any other subject in the group (all pairs blocked both ways).
                </div>
              </button>
            </div>

            {/* Subject Selection Area */}
            <div style={{ padding: '12px', borderRadius: '10px', border: '1px solid var(--line)', backgroundColor: 'var(--bg)', marginBottom: '12px' }}>
              {newRestrMode === 'mutual_group' ? (
                <SubjectTagPicker
                  label="Mutually Exclusive Subjects (Pick 2 or more)"
                  helperText="Tip: Use / to group equivalent alias codes together (e.g. FNG/FEN). All distinct subjects in this list block each other in both directions."
                  codes={newRestrGroupMembers}
                  onChange={(next) => { setNewRestrGroupMembers(next); setNewRestrFeedback(null); }}
                  subjectDirectory={subjectDirectory}
                  subjectCodeMap={subjectCodeMap}
                  allowAliases
                  tone="rose"
                  placeholder="Type code(s), e.g. ENG, FNG/FEN, HIN"
                />
              ) : (
                <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(min(100%, 280px), 1fr))', gap: '14px' }}>
                    <SubjectTagPicker
                      label="1. Student Programme(s)"
                      helperText="Which programme(s) does this rule apply to? (e.g. ENG)"
                      codes={newRestrProgCodes}
                      onChange={(next) => { setNewRestrProgCodes(next); setNewRestrFeedback(null); }}
                      subjectDirectory={subjectDirectory}
                      subjectCodeMap={subjectCodeMap}
                      tone="accent"
                      placeholder="e.g. ENG"
                    />
                    <SubjectTagPicker
                      label="2. Restricted Paper Subject(s) — Multiple Allowed"
                      helperText="Pick or type 1, 2, or more subjects that cannot be taken (press Enter or + Add after each)."
                      codes={newRestrCourseCodes}
                      onChange={(next) => { setNewRestrCourseCodes(next); setNewRestrFeedback(null); }}
                      subjectDirectory={subjectDirectory}
                      subjectCodeMap={subjectCodeMap}
                      tone="rose"
                      placeholder="e.g. FNG, FEN, HIN"
                    />
                  </div>
                  <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px', alignItems: 'center', paddingTop: '8px', borderTop: '1px dashed var(--line)' }}>
                    <span style={{ fontSize: '11.5px', fontWeight: 700, color: 'var(--muted)' }}>Direction:</span>
                    <TogglePill
                      active={newRestrBidirectional}
                      label="↔ Both Ways (Bidirectional)"
                      onClick={() => setNewRestrBidirectional(true)}
                      tone="rose"
                    />
                    <TogglePill
                      active={!newRestrBidirectional}
                      label="→ One-Way Only"
                      onClick={() => setNewRestrBidirectional(false)}
                      tone="amber"
                    />
                    <span style={{ fontSize: '11px', color: 'var(--muted)' }}>
                      {newRestrBidirectional
                        ? 'Blocks Programme → Restricted AND Restricted → Programme.'
                        : 'Only blocks Programme → Restricted papers.'}
                    </span>
                  </div>
                </div>
              )}
            </div>

            {/* Live Preview Box */}
            <div style={{
              padding: '10px 12px',
              borderRadius: '9px',
              border: `1px solid ${newPairPreview.length > 0 ? 'rgba(225, 29, 72, 0.30)' : 'var(--line)'}`,
              backgroundColor: newPairPreview.length > 0 ? 'var(--rose-soft)' : 'var(--surface-subtle)',
              marginBottom: '12px',
              fontSize: '12px'
            }}>
              {newPairPreview.length > 0 ? (
                <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                  <div style={{ fontWeight: 800, color: 'var(--rose-ink)' }}>
                    Rule Preview — {newPairPreview.length} restricted pair{newPairPreview.length === 1 ? '' : 's'}
                    {newRestrMode === 'mutual_group' ? ' (all pairs both ways)' : (newRestrBidirectional ? ' (both ways)' : ' (one-way)')}
                  </div>
                  <div style={{ fontWeight: 700, color: 'var(--ink)', lineHeight: 1.5 }}>
                    {newPairPreview.join('   ·   ')}
                  </div>
                  <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                    Categories: {newRestrCategories.length > 0 ? `Only ${newRestrCategories.join(', ')}` : 'All non-excluded'}
                    {newRestrExcludeCategories.length > 0 ? ` · Excluding ${newRestrExcludeCategories.join(', ')}` : ''}
                    {newRestrApplyStreams.length > 0 ? ` · Streams: ${newRestrApplyStreams.join(', ')}` : ' · All streams'}
                    {newRestrApplySemesters.length > 0 ? ` · Sem: S${newRestrApplySemesters.join(', S')}` : ''}
                    {newRestrBlocksExit ? ' · Blocks Degree Exit' : ''}
                  </div>
                </div>
              ) : (
                <span style={{ color: 'var(--muted)', fontSize: '11.5px' }}>
                  {newRestrMode === 'mutual_group'
                    ? 'Add at least 2 subjects above to preview every blocked pair.'
                    : 'Add at least 1 Student Programme and 1 Restricted Paper Subject above to preview this rule.'}
                </span>
              )}
            </div>

            {/* Category & Scope Pills */}
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(min(100%, 240px), 1fr))', gap: '10px', padding: '10px 12px', borderRadius: '9px', border: '1px solid var(--line)', backgroundColor: 'var(--bg)', marginBottom: '12px' }}>
              <div>
                <div style={editorStyles.fieldLabel}>Exclude Categories (ignored)</div>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '5px' }}>
                  {foundationCategories.map((fc) => (
                    <TogglePill
                      key={fc.code}
                      active={newRestrExcludeCategories.includes(fc.code)}
                      label={fc.code}
                      onClick={() => setNewRestrExcludeCategories((prev) => (
                        prev.includes(fc.code) ? prev.filter((c) => c !== fc.code) : [...prev, fc.code]
                      ))}
                      tone="amber"
                    />
                  ))}
                </div>
              </div>
              <div>
                <div style={editorStyles.fieldLabel}>Restrict Only Categories (none = all non-excluded)</div>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '5px' }}>
                  {allSelectableCategories.map((cat) => (
                    <TogglePill
                      key={cat}
                      active={newRestrCategories.includes(cat)}
                      label={cat}
                      onClick={() => setNewRestrCategories((prev) => (
                        prev.includes(cat) ? prev.filter((c) => c !== cat) : [...prev, cat]
                      ))}
                    />
                  ))}
                </div>
              </div>
              <div>
                <div style={editorStyles.fieldLabel}>Applicable Streams (none = All)</div>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '5px' }}>
                  {(draft.streams || []).map((s) => (
                    <TogglePill
                      key={s.id}
                      active={newRestrApplyStreams.includes(s.id)}
                      label={s.id}
                      onClick={() => setNewRestrApplyStreams((prev) => (
                        prev.includes(s.id) ? prev.filter((x) => x !== s.id) : [...prev, s.id]
                      ))}
                    />
                  ))}
                </div>
              </div>
              <div>
                <div style={editorStyles.fieldLabel}>Applicable Semesters (none = All)</div>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '4px' }}>
                  {[1, 2, 3, 4, 5, 6, 7, 8].map((sem) => (
                    <TogglePill
                      key={sem}
                      active={newRestrApplySemesters.includes(sem)}
                      label={`S${sem}`}
                      onClick={() => setNewRestrApplySemesters((prev) => (
                        prev.includes(sem) ? prev.filter((x) => x !== sem) : [...prev, sem]
                      ))}
                    />
                  ))}
                </div>
              </div>
            </div>

            {/* Optional Metadata */}
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '10px', marginBottom: '12px' }}>
              <div>
                <div style={editorStyles.fieldLabel}>Rule Name (optional — auto-named if blank)</div>
                <input
                  type="text"
                  value={newRestrName}
                  onChange={(e) => setNewRestrName(e.target.value)}
                  style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                  placeholder={autoRuleName || 'e.g. Language Mutual Restriction'}
                />
              </div>
              <div>
                <div style={editorStyles.fieldLabel}>Clause / Regulation Ref (optional)</div>
                <input
                  type="text"
                  value={newRestrClause}
                  onChange={(e) => setNewRestrClause(e.target.value)}
                  style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                  placeholder="e.g. UO/2025/123"
                />
              </div>
              <div>
                <div style={editorStyles.fieldLabel}>Note Shown in Alerts (optional)</div>
                <input
                  type="text"
                  value={newRestrNote}
                  onChange={(e) => setNewRestrNote(e.target.value)}
                  style={{ ...editorStyles.input, backgroundColor: 'var(--panel)' }}
                  placeholder="Short reason for the restriction"
                />
              </div>
            </div>

            {/* Inline Feedback + Action Bar */}
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px' }}>
              <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12px', fontWeight: 700, cursor: 'pointer', color: newRestrBlocksExit ? 'var(--rose-ink)' : 'var(--ink)' }}>
                <input
                  type="checkbox"
                  checked={newRestrBlocksExit}
                  onChange={(e) => setNewRestrBlocksExit(e.target.checked)}
                />
                Block Degree Exit unless PRN Permitted
              </label>

              <button
                type="button"
                style={editorStyles.primaryBtn}
                onClick={handleAddRestrictionRule}
              >
                <Plus size={14} /> Add Restriction Rule
              </button>
            </div>

            {newRestrFeedback && (
              <div
                role="status"
                style={{
                  marginTop: '10px',
                  padding: '8px 11px',
                  borderRadius: '8px',
                  fontSize: '12px',
                  fontWeight: 600,
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'space-between',
                  gap: '8px',
                  backgroundColor: newRestrFeedback.type === 'error' ? 'var(--danger-soft)' : 'var(--success-soft)',
                  border: `1px solid ${newRestrFeedback.type === 'error' ? 'rgba(239, 68, 68, 0.35)' : 'rgba(16, 185, 129, 0.35)'}`,
                  color: newRestrFeedback.type === 'error' ? 'var(--danger-ink)' : 'var(--success-ink)'
                }}
              >
                <span style={{ display: 'inline-flex', alignItems: 'center', gap: '6px' }}>
                  {newRestrFeedback.type === 'error' ? <AlertCircle size={14} /> : <CheckCircle2 size={14} />}
                  {newRestrFeedback.text}
                </span>
                <button
                  type="button"
                  onClick={() => setNewRestrFeedback(null)}
                  style={{ background: 'none', border: 'none', color: 'inherit', padding: '2px', cursor: 'pointer', boxShadow: 'none' }}
                  aria-label="Dismiss feedback"
                >
                  <X size={13} />
                </button>
              </div>
            )}
          </div>

          {/* LIVE TESTER */}
          <div style={editorStyles.card}>
            <h4 style={editorStyles.sectionTitle}>Live Restriction Rule Tester</h4>
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(190px, 1fr))', gap: '8px' }}>
              <div>
                <label style={editorStyles.fieldLabel}>Student Programme Subject Code</label>
                <div style={{ display: 'flex', gap: '5px' }}>
                  <input
                    type="text"
                    value={testRestrProgCode}
                    onChange={(e) => setTestRestrProgCode(e.target.value.toUpperCase())}
                    placeholder="e.g. ENG"
                    style={{ ...editorStyles.input, flex: 1 }}
                  />
                  {subjectDirectory.length > 0 && (
                    <select
                      value=""
                      onChange={(e) => e.target.value && setTestRestrProgCode(e.target.value)}
                      style={{ ...editorStyles.input, width: '92px' }}
                      aria-label="Pick test programme subject"
                    >
                      <option value="">Pick</option>
                      {subjectDirectory.map((s) => (
                        <option key={s.code} value={s.code}>{s.code} — {s.name}</option>
                      ))}
                    </select>
                  )}
                </div>
              </div>
              <div>
                <label style={editorStyles.fieldLabel}>Course Code Selected</label>
                <input
                  type="text"
                  value={testRestrCourseCode}
                  onChange={(e) => setTestRestrCourseCode(e.target.value.toUpperCase())}
                  placeholder="e.g. KU1DSCFNG101"
                  style={{ ...editorStyles.input, fontFamily: 'monospace' }}
                />
              </div>
              <div>
                <label style={editorStyles.fieldLabel}>Stream (optional)</label>
                <select
                  value={testRestrStream}
                  onChange={(e) => setTestRestrStream(e.target.value)}
                  style={editorStyles.input}
                >
                  <option value="">Any Stream</option>
                  {(draft.streams || []).map((s) => (
                    <option key={s.id} value={s.id}>{s.id}</option>
                  ))}
                </select>
              </div>
            </div>
            {testRestrProgCode.trim() && testRestrCourseCode.trim() ? (() => {
              const pCode = testRestrProgCode.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
              const cObj = { courseCode: testRestrCourseCode.trim(), courseName: '', seatNumber: `XX24${pCode}R001`, programTermName: '' };
              const cInfo = classifyFyugpCourse(cObj, subjectCodeMap, draft, testRestrStream);
              const res = evaluateStudentCourseRestrictions(
                { prn: 'TEST_PRN', programTerms: [] },
                [{ course: cObj, info: cInfo }],
                { currentSeatProgrammeCode: pCode, hasProgrammeChange: false },
                draft,
                null,
                pCode,
                subjectCodeMap,
                testRestrStream || (draft.streams?.[0]?.id || '')
              );
              const enabledRules = courseRestrictionRules.filter((r) => r.enabled !== false);
              let clearHint = '';
              if (!res.hasUnpermittedViolation) {
                if (enabledRules.length === 0) {
                  clearHint = ' (no enabled rules yet)';
                } else {
                  const excludedBy = enabledRules.filter((r) =>
                    Array.isArray(r.excludeCourseCategories) &&
                    cInfo.category &&
                    r.excludeCourseCategories.includes(cInfo.category)
                  );
                  if (excludedBy.length > 0) {
                    clearHint = ` — category ${cInfo.category} is excluded by: ${excludedBy.map((r) => r.name).join(', ')}`;
                  }
                }
              }
              return (
                <div style={{
                  marginTop: '9px',
                  padding: '8px 11px',
                  borderRadius: '8px',
                  fontSize: '12px',
                  fontWeight: 700,
                  backgroundColor: res.hasUnpermittedViolation ? 'var(--rose-soft)' : 'var(--success-soft)',
                  border: `1px solid ${res.hasUnpermittedViolation ? 'rgba(225, 29, 72, 0.35)' : 'rgba(5, 150, 105, 0.35)'}`,
                  color: res.hasUnpermittedViolation ? 'var(--rose-ink)' : 'var(--success-ink)'
                }}>
                  {res.hasUnpermittedViolation
                    ? `FLAGGED — ${res.flags.map((f) => `${f.ruleName} [${f.conflictPairs.join(', ')}]${f.blocksExit ? ' (BLOCKS EXIT)' : ''}`).join(' | ')}`
                    : `CLEAR — ${pCode} taking ${testRestrCourseCode.trim()} (${cInfo.category || 'N/A'}, S${cInfo.semester || '-'}) is allowed${clearHint}`}
                </div>
              );
            })() : (
              <div style={{ marginTop: '8px', fontSize: '11.5px', color: 'var(--muted)' }}>
                Enter or pick a Student Programme Subject Code and Course Code above to test all active rules live.
              </div>
            )}
          </div>
        </div>
        );
      })()}

      {/* Sticky Unsaved Changes Bar */}
      {isDirty && (
        <div
          style={{
            position: 'sticky',
            bottom: 0,
            zIndex: 20,
            marginTop: '6px',
            padding: '10px 14px',
            borderRadius: '11px',
            backgroundColor: 'var(--panel-elevated, var(--panel))',
            border: '1.5px solid var(--accent)',
            boxShadow: '0 8px 24px rgba(0, 0, 0, 0.22)',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            gap: '12px',
            flexWrap: 'wrap'
          }}
        >
          <span style={{ fontSize: '12.5px', fontWeight: 700, color: 'var(--ink)', display: 'inline-flex', alignItems: 'center', gap: '7px' }}>
            <AlertCircle size={15} color="var(--warning)" />
            You have unsaved rule changes — click <strong>Save &amp; Apply Rules</strong> to update student evaluations.
          </span>
          <button
            type="button"
            style={editorStyles.primaryBtn}
            onClick={handleSave}
          >
            <Save size={14} /> Save &amp; Apply Rules
          </button>
        </div>
      )}
    </div>
  );
};

export default FyugpRulesEditor;
