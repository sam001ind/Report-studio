import { useState, useMemo, useEffect, useRef, useCallback } from 'react';
import { useNavigate } from 'react-router-dom';
import {
  ArrowLeft,
  UploadCloud,
  Download,
  FileSpreadsheet,
  Search,
  X,
  GraduationCap,
  Layers,
  BookOpen,
  Users,
  Trash2,
  HardDrive,
  RefreshCw,
  ChevronLeft,
  ChevronRight,
  ChevronDown,
  ChevronUp,
  Eye,
  LayoutGrid,
  Table as TableIcon,
  CheckCircle2,
  AlertCircle,
  Plus,
  CheckSquare,
  Square,
  Database,
  Building2,
  ArrowRightLeft,
  SlidersHorizontal,
  ShieldAlert,
  ShieldCheck
} from 'lucide-react';
import { supabase } from '../supabaseClient';
import { useAuth } from '../context/AuthContext';
import ThemeToggle from '../components/ThemeToggle';
import useEscapeKey from '../utils/useEscapeKey';
import { loadSavedLookups } from '../data/admissionLookups';
import {
  loadEncryptedCollegeEmails,
  fetchCollegeEmailsFromSupabase
} from '../utils/venueEmailHelpers';
import { parseAdmissionWideWorkbookBuffer } from '../utils/excelParser';
import { downloadGuidedExcelTemplate, EXCEL_IMPORT_TEMPLATES } from '../utils/excelTemplateBuilder';
import {
  extractStudentCoursesFromWorkbook,
  streamExtractStudentCoursesFromXlsxBuffer,
  mergeStudentCourseEntries,
  aggregateCoursesByStudent,
  buildAggregatedStudentWorkbook,
  buildFyugpAuditReportWorkbook,
  buildFyugpCollegeSummaryWorkbook,
  buildFyugpSubjectSummaryWorkbook,
  triggerWorkbookDownload,
  DEFAULT_MAX_RAW_DETAIL_ROWS,
  extractSemesterBadge,
  extractCompactProgrammeLabel,
  extractDistinctTermBadge,
  getProgramTermSortWeight,
  parseDelimitedCourseText,
  removeEntriesBySignatures,
  removeEntriesBySourceFiles,
  normalizeStudentCourseEntry,
  buildEntrySignature,
  analyzeStudentCourseQuality,
  isScientificOrMaskedId
} from '../utils/studentCourseHelpers';
import {
  saveEntriesToIndexedDb,
  appendEntriesToIndexedDb,
  loadEntriesFromIndexedDb,
  clearIndexedDbBackup,
  getIndexedDbBackupMeta,
  loadEncryptedStudentCourses,
  saveEncryptedStudentCourses,
  buildStudentCourseBackupBlob,
  parseStudentCourseBackupBytes,
  getLocalDiskVaultMeta,
  saveEntriesToLocalDiskVault,
  loadEntriesFromLocalDiskVault,
  clearLocalDiskVault,
  loadPrnCoursePermissions,
  savePrnCoursePermissions,
  buildPrnPermissionsMap,
  parseBulkPrnPermissionsText
} from '../utils/studentCourseStorage';
import {
  classifyFyugpCourse,
  detectProgrammeStream,
  evaluateStudentFyugpEligibility,
  normalizeFyugpCourseCode
} from '../utils/fyugpAuditHelpers';
import {
  courseResultKey,
  formatCourseResult,
  formatScore,
  isNotPassed,
  lookupCourseResult
} from '../utils/courseResultHelpers';
import {
  loadFyugpRulesConfig,
  getStreamBadgeStyle,
  FYUGP_RULES_STORAGE_KEY,
  FYUGP_PROFILES_STORAGE_KEY,
  FYUGP_RULES_UPDATED_EVENT,
  SEMESTER_PAPER_RULE_SEMESTERS,
  semesterPaperPermissionId
} from '../data/fyugpRulesConfig';
import FyugpRulesEditor from '../components/FyugpRulesEditor';
import {
  loadSubjectIdentifications,
  buildSubjectCodeMap,
  SUBJECT_IDENTIFICATION_STORAGE_KEY,
  SUBJECT_IDENTIFICATION_UPDATED_EVENT
} from '../data/subjectIdentificationData';

const SHEET_UPLOAD_META_STORAGE_KEY = 'opsgrid_student_course_sheet_meta_v1';

const RESULT_COLORS = { passed: '#059669', failed: '#be123c', absent: '#be123c', pending: 'var(--info-ink)' };

const STREAM_ORDER = { FYUGP: 1, FYIMP: 2, SLL: 3, Other: 4 };

const MONTH_NAME_MAP = {
  jan: 0, january: 0,
  feb: 1, february: 1,
  mar: 2, march: 2,
  apr: 3, april: 3,
  may: 4,
  jun: 5, june: 5,
  jul: 6, july: 6,
  aug: 7, august: 7,
  sep: 8, sept: 8, september: 8,
  oct: 9, october: 9,
  nov: 10, november: 10,
  dec: 11, december: 11
};

const loadSheetUploadMeta = () => {
  try {
    const raw = window.localStorage.getItem(SHEET_UPLOAD_META_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? parsed : {};
  } catch {
    return {};
  }
};

const saveSheetUploadMeta = (metaMap) => {
  try {
    window.localStorage.setItem(SHEET_UPLOAD_META_STORAGE_KEY, JSON.stringify(metaMap || {}));
  } catch {
    // Ignore storage quota/privacy errors
  }
};

const extractDateFromFilename = (fileName = '') => {
  const s = String(fileName || '');
  // Match e.g. 19-December-2026 or 20_Dec_2026
  const m1 = s.match(/(?:^|[^0-9])(\d{1,2})[-_\s]([A-Za-z]{3,9})[-_\s](\d{4})(?:$|[^0-9])/);
  if (m1) {
    const day = Number(m1[1]);
    const month = MONTH_NAME_MAP[m1[2].toLowerCase()];
    const year = Number(m1[3]);
    if (month !== undefined && day >= 1 && day <= 31 && year >= 2000 && year <= 2100) {
      const d = new Date(year, month, day);
      if (!Number.isNaN(d.getTime())) return d;
    }
  }
  // Match e.g. 2026-12-19
  const m2 = s.match(/(?:^|[^0-9])(\d{4})-(\d{1,2})-(\d{1,2})(?:$|[^0-9])/);
  if (m2) {
    const year = Number(m2[1]);
    const month = Number(m2[2]) - 1;
    const day = Number(m2[3]);
    if (month >= 0 && month <= 11 && day >= 1 && day <= 31 && year >= 2000 && year <= 2100) {
      const d = new Date(year, month, day);
      if (!Number.isNaN(d.getTime())) return d;
    }
  }
  // Match e.g. 19-12-2026
  const m3 = s.match(/(?:^|[^0-9])(\d{1,2})-(\d{1,2})-(\d{4})(?:$|[^0-9])/);
  if (m3) {
    const day = Number(m3[1]);
    const month = Number(m3[2]) - 1;
    const year = Number(m3[3]);
    if (month >= 0 && month <= 11 && day >= 1 && day <= 31 && year >= 2000 && year <= 2100) {
      const d = new Date(year, month, day);
      if (!Number.isNaN(d.getTime())) return d;
    }
  }
  return null;
};

const formatSheetDate = (dateOrIso, { withTime = false } = {}) => {
  if (!dateOrIso) return '—';
  const d = dateOrIso instanceof Date ? dateOrIso : new Date(dateOrIso);
  if (Number.isNaN(d.getTime())) return '—';
  const datePart = d.toLocaleDateString('en-GB', {
    day: '2-digit',
    month: 'short',
    year: 'numeric'
  });
  if (!withTime) return datePart;
  const timePart = d.toLocaleTimeString('en-US', {
    hour: 'numeric',
    minute: '2-digit',
    hour12: true
  });
  return `${datePart}, ${timePart}`;
};

const getProgrammeTagStyle = (tag, rulesConfig = null) => getStreamBadgeStyle(tag, rulesConfig);

const getCourseCategoryStyle = (cInfo, discRole = '') => {
  if (cInfo.isInternship) {
    return {
      groupKey: 'internship',
      groupTitle: 'Internship (2 cr)',
      tag: 'Internship · 2 cr',
      bg: 'rgba(217, 119, 6, 0.13)',
      border: 'rgba(217, 119, 6, 0.36)',
      color: 'var(--warning-ink)'
    };
  }
  if (cInfo.isFoundation) {
    return {
      groupKey: 'foundation',
      groupTitle: 'General Foundation Courses (AEC / MDC / VAC / SEC)',
      tag: `Gen. Foundation · ${cInfo.category}${cInfo.isKks ? ' · KKS ★' : ''}`,
      bg: cInfo.isKks ? 'rgba(5, 150, 105, 0.13)' : 'rgba(2, 132, 199, 0.12)',
      border: cInfo.isKks ? 'rgba(5, 150, 105, 0.36)' : 'rgba(2, 132, 199, 0.34)',
      color: cInfo.isKks ? '#047857' : '#0369a1'
    };
  }
  if (discRole.startsWith('Major')) {
    return {
      groupKey: 'major',
      groupTitle: `${discRole} Discipline (DSC / DSE)`,
      tag: `${discRole} · ${cInfo.category} · ${cInfo.subjectCode}`,
      bg: 'rgba(79, 70, 229, 0.12)',
      border: 'rgba(79, 70, 229, 0.34)',
      color: 'var(--indigo-ink)'
    };
  }
  if (discRole.startsWith('Minor')) {
    return {
      groupKey: 'minor',
      groupTitle: 'Minor Discipline (DSC / DSE)',
      tag: `${discRole} · ${cInfo.category} · ${cInfo.subjectCode}`,
      bg: 'rgba(13, 148, 136, 0.12)',
      border: 'rgba(13, 148, 136, 0.34)',
      color: 'var(--teal-ink)'
    };
  }
  return {
    groupKey: 'other',
    groupTitle: 'Other Discipline Courses',
    tag: `Discipline · ${cInfo.category} · ${cInfo.subjectCode}`,
    bg: 'rgba(100, 116, 139, 0.12)',
    border: 'rgba(100, 116, 139, 0.3)',
    color: 'var(--muted)'
  };
};

const styles = {
  page: {
    minHeight: '100vh',
    backgroundColor: 'var(--bg)',
    color: 'var(--ink)',
    fontFamily: 'var(--font-family, Inter, sans-serif)',
    display: 'flex',
    flexDirection: 'column'
  },
  header: {
    position: 'sticky',
    top: 0,
    zIndex: 35,
    padding: '14px 28px',
    borderBottom: '1px solid var(--line)',
    backgroundColor: 'var(--panel)',
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    flexWrap: 'wrap',
    gap: '12px'
  },
  main: {
    width: '100%',
    maxWidth: '1460px',
    margin: '0 auto',
    padding: '22px 28px 60px',
    display: 'flex',
    flexDirection: 'column',
    gap: '16px',
    boxSizing: 'border-box'
  },
  card: {
    backgroundColor: 'var(--panel)',
    border: '1px solid var(--line)',
    borderRadius: '14px',
    padding: '18px',
    boxShadow: 'var(--shadow-sm)'
  },
  btn: {
    backgroundColor: 'var(--panel)',
    color: 'var(--ink)',
    border: '1px solid var(--line)',
    padding: '8px 13px',
    borderRadius: '9px',
    cursor: 'pointer',
    fontSize: '12.5px',
    fontWeight: 600,
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px'
  },
  primaryBtn: {
    backgroundColor: 'var(--accent)',
    color: '#ffffff',
    border: '1px solid var(--accent)',
    padding: '8px 14px',
    borderRadius: '9px',
    cursor: 'pointer',
    fontSize: '12.5px',
    fontWeight: 700,
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px'
  },
  dangerBtn: {
    backgroundColor: '#dc2626',
    color: '#ffffff',
    border: '1px solid #dc2626',
    padding: '7px 13px',
    borderRadius: '9px',
    cursor: 'pointer',
    fontSize: '12px',
    fontWeight: 700,
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px'
  },
  input: {
    padding: '8px 12px',
    borderRadius: '9px',
    border: '1px solid var(--line)',
    backgroundColor: 'var(--bg)',
    color: 'var(--ink)',
    fontSize: '13px',
    boxSizing: 'border-box'
  },
  kpiGrid: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fit, minmax(210px, 1fr))',
    gap: '12px'
  },
  kpiCard: {
    backgroundColor: 'var(--panel)',
    border: '1px solid var(--line)',
    borderRadius: '13px',
    padding: '15px 16px',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    gap: '12px'
  }
};

const EMPTY_MANUAL_FORM = {
  prn: '',
  seatNumber: '',
  faculty: '',
  programTermName: '',
  courseCode: '',
  courseName: '',
  section: '',
  bundleNumber: '',
  marks: '',
  remark: '',
  amMaxMarks: '',
  atMaxMarks: '',
  teachingLearningMethod: '',
  assessmentType: '',
  assessmentMethod: '',
  userName: '',
  importedOn: '',
  userType: '',
  importType: '',
  adecName: ''
};

const SEMESTER_PAPER_PERMISSION_OPTIONS = [
  { id: semesterPaperPermissionId(), label: 'Semester Paper Count (All Semesters)' },
  ...SEMESTER_PAPER_RULE_SEMESTERS.map((sem) => ({
    id: semesterPaperPermissionId(sem),
    label: `Semester Paper Count (Sem ${sem})`
  }))
];

const StudentCourseAggregatorPage = () => {
  const navigate = useNavigate();
  const { user, vaultReady } = useAuth();
  const fileInputRef = useRef(null);
  const backupFileInputRef = useRef(null);

  const [idbBackupMeta, setIdbBackupMeta] = useState(null);
  const [diskVaultAvailable, setDiskVaultAvailable] = useState(false);
  const [diskVaultMeta, setDiskVaultMeta] = useState(null);
  const [rawEntries, setRawEntries] = useState([]);
  const rawEntriesRef = useRef([]);
  const hasLocalMutationRef = useRef(false);
  const mutationQueueRef = useRef(Promise.resolve());
  const loadSeqRef = useRef(0);
  const loadAbortRef = useRef(null);
  const maxLoadPctRef = useRef(0);
  const [loadingInitial, setLoadingInitial] = useState(true);
  const [fetchProgress, setFetchProgress] = useState(null); // { pct, stage, done, total } | null
  const [isProcessing, setIsProcessing] = useState(false);
  const [isSyncing, setIsSyncing] = useState(false);
  const [syncProgress, setSyncProgress] = useState(null); // { done, total } | null
  const [syncSource, setSyncSource] = useState('local_indexeddb'); // 'local_indexeddb' | 'encrypted_cache'
  const [isDragOver, setIsDragOver] = useState(false);
  const [showDropzone, setShowDropzone] = useState(true);
  const [banner, setBanner] = useState(null); // { type: 'success' | 'error' | 'info', text }

  // View & Filter states
  const [groupMode, setGroupMode] = useState('prn_only'); // 'prn_only' | 'prn_seat'
  const [viewMode, setViewMode] = useState('cards'); // 'cards' | 'table'
  const [sortBy, setSortBy] = useState('terms_desc'); // 'terms_desc' | 'prn' | 'courses_desc'
  const [searchQuery, setSearchQuery] = useState('');
  const [filterSemester, setFilterSemester] = useState('ALL');
  const [filterTerm, setFilterTerm] = useState('ALL');
  const [filterSourceFile, setFilterSourceFile] = useState('ALL');
  const [filterFaculty, setFilterFaculty] = useState('ALL');
  const [filterUserType, setFilterUserType] = useState('ALL');
  const [filterImportType, setFilterImportType] = useState('ALL');
  const [filterProgrammeTag, setFilterProgrammeTag] = useState('ALL');
  const [filterTransfer, setFilterTransfer] = useState('ALL'); // 'ALL' | 'college_transfer' | 'programme_change' | 'any_transfer'
  const [filterCollege, setFilterCollege] = useState('ALL');
  const [filterEligibility, setFilterEligibility] = useState('ALL');
  const [filterMajorSubject, setFilterMajorSubject] = useState('ALL');
  const [filterMinorSubject, setFilterMinorSubject] = useState('ALL');
  const [courseLayout, setCourseLayout] = useState('category'); // 'category' (FYUGP Groups) | 'semester'
  const [courseFocus, setCourseFocus] = useState('ALL'); // 'ALL' | 'foundation' | 'discipline' | 'internship'
  const [showSheetsStrip, setShowSheetsStrip] = useState(false);
  const [showAdvancedFilters, setShowAdvancedFilters] = useState(false);
  const [multiTermOnly, setMultiTermOnly] = useState(false);
  const [multiSeatOnly, setMultiSeatOnly] = useState(false);

  // Live College Code -> College Name map from College Email Directory + College Master
  const [collegeNameMap, setCollegeNameMap] = useState(() => {
    const map = {};
    try {
      const lookups = loadSavedLookups();
      const colleges = Array.isArray(lookups?.college) ? lookups.college : [];
      for (let i = 0; i < colleges.length; i++) {
        const c = colleges[i];
        const code = String(c?.code || '').trim().toUpperCase();
        const name = String(c?.name || '').trim();
        if (code && name && !map[code]) map[code] = name;
      }
    } catch {
      // ignore
    }
    return map;
  });

  useEffect(() => {
    let active = true;
    const applyEmailRecords = (records = []) => {
      if (!active || !Array.isArray(records) || records.length === 0) return;
      setCollegeNameMap((prev) => {
        const next = { ...prev };
        for (let i = 0; i < records.length; i++) {
          const rec = records[i];
          const code = String(rec?.code || '').trim().toUpperCase();
          const name = String(rec?.name || '').trim();
          if (code && name) next[code] = name;
        }
        return next;
      });
    };

    if (!vaultReady) return () => { active = false; };
    loadEncryptedCollegeEmails().then((cached) => {
      if (cached && cached.length > 0) {
        applyEmailRecords(cached);
      } else if (user?.id) {
        fetchCollegeEmailsFromSupabase(supabase, user.id)
          .then(({ records }) => applyEmailRecords(records))
          .catch(() => {});
      }
    });
    return () => { active = false; };
  }, [user?.id, vaultReady]);

  // Live Subject Identification Master synced from Programme & College Master Definitions
  const [subjectCodeMap, setSubjectCodeMap] = useState(() =>
    buildSubjectCodeMap(loadSubjectIdentifications())
  );

  useEffect(() => {
    const refreshSubjects = () => {
      setSubjectCodeMap(buildSubjectCodeMap(loadSubjectIdentifications()));
    };
    const handleStorage = (e) => {
      if (!e.key || e.key === SUBJECT_IDENTIFICATION_STORAGE_KEY) {
        refreshSubjects();
      }
    };
    window.addEventListener(SUBJECT_IDENTIFICATION_UPDATED_EVENT, refreshSubjects);
    window.addEventListener('storage', handleStorage);
    return () => {
      window.removeEventListener(SUBJECT_IDENTIFICATION_UPDATED_EVENT, refreshSubjects);
      window.removeEventListener('storage', handleStorage);
    };
  }, []);

  // Live Configurable FYUGP / FYIMP / SLL Stream & Audit Rules
  const [rulesConfig, setRulesConfig] = useState(() => loadFyugpRulesConfig());
  const [rulesModalOpen, setRulesModalOpen] = useState(false);

  useEffect(() => {
    const refreshRules = () => {
      setRulesConfig(loadFyugpRulesConfig());
    };
    const handleRulesStorage = (e) => {
      if (!e.key || e.key === FYUGP_RULES_STORAGE_KEY || e.key === FYUGP_PROFILES_STORAGE_KEY) {
        refreshRules();
      }
    };
    window.addEventListener(FYUGP_RULES_UPDATED_EVENT, refreshRules);
    window.addEventListener('storage', handleRulesStorage);
    return () => {
      window.removeEventListener(FYUGP_RULES_UPDATED_EVENT, refreshRules);
      window.removeEventListener('storage', handleRulesStorage);
    };
  }, []);

  const enabledStreamIds = useMemo(
    () => (rulesConfig?.streams || []).filter((s) => s.enabled !== false).map((s) => s.id),
    [rulesConfig]
  );

  // Programme Terms Manager Modal
  const [termsModalOpen, setTermsModalOpen] = useState(false);
  const [termModalSearch, setTermModalSearch] = useState('');
  const [selectedTermsForDelete, setSelectedTermsForDelete] = useState([]);

  // Uploaded Sheets / Files Manager Modal & Inline Table
  const [sheetsModalOpen, setSheetsModalOpen] = useState(false);
  const [reportsModalOpen, setReportsModalOpen] = useState(false);
  const [reportSearch, setReportSearch] = useState('');
  const [isExporting, setIsExporting] = useState(null);
  const [sheetModalSearch, setSheetModalSearch] = useState('');
  const [sheetSearch, setSheetSearch] = useState('');
  const [sheetStreamFilter, setSheetStreamFilter] = useState('ALL');
  const [sheetSortBy, setSheetSortBy] = useState('upload_asc'); // 'upload_asc' | 'upload_desc' | 'semester' | 'rows_desc'
  const [sheetUploadMeta, setSheetUploadMeta] = useState(() => loadSheetUploadMeta());
  const [selectedSheetsForDelete, setSelectedSheetsForDelete] = useState([]);
  const [confirmDeleteSheet, setConfirmDeleteSheet] = useState(null);
  const [confirmInlineBulkDeleteSheets, setConfirmInlineBulkDeleteSheets] = useState(false);

  // Encrypted Local PRN University Permission (Exemption) Manager
  const [prnPermissions, setPrnPermissions] = useState([]);
  const [permissionsModalOpen, setPermissionsModalOpen] = useState(false);
  const [permMode, setPermMode] = useState('single'); // 'single' | 'bulk'
  const [permSearch, setPermSearch] = useState('');
  const [permDraftPrn, setPermDraftPrn] = useState('');
  const [permDraftRuleId, setPermDraftRuleId] = useState('eng_no_fng');
  const [permDraftOrderRef, setPermDraftOrderRef] = useState('');
  const [permDraftNote, setPermDraftNote] = useState('');
  const [permBulkText, setPermBulkText] = useState('');
  const permImportInputRef = useRef(null);

  const paperPermissionOptions = useMemo(
    () => [
      ...SEMESTER_PAPER_PERMISSION_OPTIONS,
      ...(rulesConfig?.semesterPaperRules?.exceptions || [])
        .filter((ex) => ex.situation === 'prn_list')
        .map((ex) => ({ id: ex.id, label: `Paper Count Exception: ${ex.name}` }))
    ],
    [rulesConfig]
  );

  const prnPermissionsMap = useMemo(
    () => buildPrnPermissionsMap(prnPermissions),
    [prnPermissions]
  );

  useEffect(() => {
    if (!vaultReady) return undefined;
    let active = true;
    loadPrnCoursePermissions(user?.id).then((res) => {
      if (active && res?.ok && Array.isArray(res.permissions)) {
        setPrnPermissions(res.permissions);
      }
    });
    return () => { active = false; };
  }, [user?.id, vaultReady]);

  const persistPermissionsList = async (nextList, successMsg) => {
    const res = await savePrnCoursePermissions(nextList, user?.id);
    if (res?.ok) {
      setPrnPermissions(res.permissions);
      if (successMsg) setBanner({ type: 'success', text: successMsg });
      return true;
    }
    setBanner({ type: 'error', text: res?.error || 'Failed saving PRN permissions locally.' });
    return false;
  };

  const openPermissionModalForStudent = (prn = '', ruleId = '', existingPerm = null) => {
    const fallbackRuleId =
      ruleId ||
      rulesConfig?.courseRestrictionRules?.find((r) => r.enabled !== false)?.id ||
      'eng_no_fng';
    setPermMode('single');
    setPermDraftPrn(String(prn || '').trim().toUpperCase());
    setPermDraftRuleId(existingPerm?.ruleId || fallbackRuleId);
    setPermDraftOrderRef(existingPerm?.orderRef || '');
    setPermDraftNote(existingPerm?.note || '');
    setPermissionsModalOpen(true);
  };

  const handleSaveSinglePermission = async (e) => {
    e?.preventDefault?.();
    const cleanPrn = String(permDraftPrn || '').trim().toUpperCase().replace(/\s+/g, '');
    if (!cleanPrn) {
      setBanner({ type: 'error', text: 'Enter a valid PRN to flag University permission.' });
      return;
    }
    const targetRule = permDraftRuleId || 'eng_no_fng';
    const nextRec = {
      prn: cleanPrn,
      ruleId: targetRule,
      orderRef: String(permDraftOrderRef || '').trim(),
      note: String(permDraftNote || '').trim(),
      grantedAt: new Date().toISOString()
    };
    const filtered = prnPermissions.filter((p) => !(p.prn === cleanPrn && p.ruleId === targetRule));
    const ok = await persistPermissionsList(
      [nextRec, ...filtered],
      `University permission flagged for PRN ${cleanPrn}${nextRec.orderRef ? ` (Ref: ${nextRec.orderRef})` : ''}.`
    );
    if (ok) {
      setPermDraftPrn('');
      setPermDraftOrderRef('');
      setPermDraftNote('');
    }
  };

  const handleBulkSavePermissions = async () => {
    const parsed = parseBulkPrnPermissionsText(
      permBulkText,
      permDraftRuleId || 'eng_no_fng',
      permDraftOrderRef,
      permDraftNote
    );
    if (parsed.length === 0) {
      setBanner({ type: 'error', text: 'No valid PRNs found in pasted text.' });
      return;
    }
    const mergedMap = new Map();
    for (const p of prnPermissions) mergedMap.set(`${p.prn}||${p.ruleId}`, p);
    for (const p of parsed) mergedMap.set(`${p.prn}||${p.ruleId}`, p);
    const ok = await persistPermissionsList(
      Array.from(mergedMap.values()),
      `Saved ${parsed.length} University permission exemption(s) locally.`
    );
    if (ok) {
      setPermBulkText('');
      setPermMode('single');
    }
  };

  const handleRevokePermission = async (prn, ruleId) => {
    const next = prnPermissions.filter((p) => !(p.prn === prn && p.ruleId === ruleId));
    await persistPermissionsList(next, `Removed University permission flag for PRN ${prn}.`);
  };

  const handleExportPermissionsJson = () => {
    const blob = new Blob([JSON.stringify({ version: 1, permissions: prnPermissions }, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `university_prn_permissions_${new Date().toISOString().slice(0, 10)}.json`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleImportPermissionsJson = async (file) => {
    if (!file) return;
    try {
      const txt = await file.text();
      const parsed = JSON.parse(txt);
      const list = Array.isArray(parsed) ? parsed : Array.isArray(parsed?.permissions) ? parsed.permissions : null;
      if (!list) {
        setBanner({ type: 'error', text: 'Invalid PRN permissions JSON file.' });
        return;
      }
      const mergedMap = new Map();
      for (const p of prnPermissions) mergedMap.set(`${p.prn}||${p.ruleId}`, p);
      for (const p of list) {
        const prn = String(p?.prn || '').trim().toUpperCase().replace(/\s+/g, '');
        if (!prn) continue;
        const ruleId = String(p?.ruleId || 'eng_no_fng').trim().toLowerCase() || 'eng_no_fng';
        mergedMap.set(`${prn}||${ruleId}`, {
          prn,
          ruleId,
          orderRef: String(p?.orderRef || '').trim(),
          note: String(p?.note || '').trim(),
          grantedAt: String(p?.grantedAt || new Date().toISOString())
        });
      }
      await persistPermissionsList(
        Array.from(mergedMap.values()),
        `Imported ${list.length} PRN permission record(s) into encrypted local vault.`
      );
    } catch (err) {
      setBanner({ type: 'error', text: err?.message || 'Failed importing PRN permissions JSON.' });
    }
  };

  const recordSheetUploads = useCallback((sheetNames = []) => {
    const names = Array.from(new Set((sheetNames || []).filter(Boolean)));
    if (names.length === 0) return;
    const nowIso = new Date().toISOString();
    setSheetUploadMeta((prev) => {
      const next = { ...(prev || {}) };
      let maxOrder = 0;
      for (const meta of Object.values(next)) {
        const ord = Number(meta?.order || 0);
        if (ord > maxOrder) maxOrder = ord;
      }
      for (const name of names) {
        if (!next[name]) {
          maxOrder += 1;
          next[name] = { uploadedAt: nowIso, order: maxOrder };
        } else {
          next[name] = { ...next[name], uploadedAt: nowIso };
        }
      }
      saveSheetUploadMeta(next);
      return next;
    });
  }, []);

  const pruneSheetUploadMeta = useCallback((removedNames = [], { clearAll = false } = {}) => {
    setSheetUploadMeta((prev) => {
      const next = clearAll ? {} : { ...(prev || {}) };
      if (!clearAll) {
        for (const name of removedNames || []) {
          delete next[name];
        }
      }
      saveSheetUploadMeta(next);
      return next;
    });
  }, []);

  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(25);
  const [expandedCards, setExpandedCards] = useState({});
  const [selectedStudentKey, setSelectedStudentKey] = useState(null);
  const [foundationCodesStudentKey, setFoundationCodesStudentKey] = useState(null);
  const showFoundationCourseCodes = Boolean(selectedStudentKey) && foundationCodesStudentKey === selectedStudentKey;

  // Bulk selection & confirmations
  const [selectedKeys, setSelectedKeys] = useState([]);
  const [confirmBulkDelete, setConfirmBulkDelete] = useState(false);
  const [confirmFilteredDelete, setConfirmFilteredDelete] = useState(false);
  const [confirmClearAll, setConfirmClearAll] = useState(false);
  const [confirmDeleteTerm, setConfirmDeleteTerm] = useState(null);

  // Bulk Add / Paste Modal
  const [bulkAddOpen, setBulkAddOpen] = useState(false);

  // Close top-most open modal on Escape
  useEscapeKey(
    Boolean(selectedStudentKey || rulesModalOpen || permissionsModalOpen || reportsModalOpen || termsModalOpen || sheetsModalOpen || bulkAddOpen),
    () => {
      if (rulesModalOpen) setRulesModalOpen(false);
      else if (permissionsModalOpen) setPermissionsModalOpen(false);
      else if (reportsModalOpen) setReportsModalOpen(false);
      else if (termsModalOpen) setTermsModalOpen(false);
      else if (sheetsModalOpen) setSheetsModalOpen(false);
      else if (bulkAddOpen) setBulkAddOpen(false);
      else if (selectedStudentKey) setSelectedStudentKey(null);
    }
  );
  const [bulkAddTab, setBulkAddTab] = useState('paste'); // 'paste' | 'single'
  const [pasteText, setPasteText] = useState('');
  const [manualForm, setManualForm] = useState(EMPTY_MANUAL_FORM);

  const commitEntriesState = (nextEntries) => {
    rawEntriesRef.current = nextEntries;
    setRawEntries(nextEntries);
  };

  const getSessionAccessToken = useCallback(async () => {
    try {
      const { data } = await supabase.auth.getSession();
      return data?.session?.access_token || '';
    } catch {
      return '';
    }
  }, []);

  const syncDiskVaultSnapshot = useCallback(async (entriesList) => {
    if (!user?.id) return { ok: false, unsupported: true };
    const token = await getSessionAccessToken();
    if (!token) return { ok: false, unsupported: true };
    if (!Array.isArray(entriesList) || entriesList.length === 0) {
      const delRes = await clearLocalDiskVault(user.id, token);
      if (delRes?.ok) {
        setDiskVaultAvailable(true);
        setDiskVaultMeta({ count: 0, savedAt: '' });
      }
      return delRes;
    }
    const diskRes = await saveEntriesToLocalDiskVault(entriesList, user.id, token);
    if (diskRes?.ok) {
      setDiskVaultAvailable(true);
      setDiskVaultMeta({ count: diskRes.count, savedAt: diskRes.savedAt });
    }
    return diskRes;
  }, [user?.id, getSessionAccessToken]);

  const syncIndexedDbSnapshot = useCallback(async (entriesList) => {
    const res = await saveEntriesToIndexedDb(entriesList, user?.id, (prog) => setSyncProgress(prog));
    if (res?.ok) {
      setIdbBackupMeta({ count: res.count, savedAt: res.savedAt });
    }
    await saveEncryptedStudentCourses(entriesList);
    const diskRes = await syncDiskVaultSnapshot(entriesList);
    return { ...res, diskOk: Boolean(diskRes?.ok) };
  }, [user?.id, syncDiskVaultSnapshot]);

  const reportFetchProgress = useCallback((seq, nextPct, stage, done = 0, total = 0) => {
    if (loadSeqRef.current !== seq) return;
    const clamped = Math.min(100, Math.max(0, Math.round(Number(nextPct) || 0)));
    const stablePct = Math.max(maxLoadPctRef.current, clamped);
    maxLoadPctRef.current = stablePct;
    setFetchProgress((prev) => {
      if (
        prev &&
        prev.pct === stablePct &&
        prev.stage === stage &&
        prev.done === done &&
        prev.total === total
      ) {
        return prev;
      }
      return { pct: stablePct, stage, done, total };
    });
  }, []);

  const loadSavedEntries = useCallback(async (force = false) => {
    if (!vaultReady) return;
    if (loadAbortRef.current) {
      loadAbortRef.current.abort();
    }
    const controller = new AbortController();
    loadAbortRef.current = controller;
    const seq = ++loadSeqRef.current;
    maxLoadPctRef.current = 0;

    setLoadingInitial(true);
    setFetchProgress({ pct: 0, done: 0, total: 0, stage: 'Checking local vault...' });

    const token = user?.id ? await getSessionAccessToken() : '';
    if (loadSeqRef.current !== seq || controller.signal.aborted) return;

    const [idbMeta, metaRes] = await Promise.all([
      getIndexedDbBackupMeta(user?.id),
      user?.id && token
        ? getLocalDiskVaultMeta(user.id, token)
        : Promise.resolve({ ok: false, available: false, exists: false, count: 0, savedAt: '' })
    ]);
    if (loadSeqRef.current !== seq || controller.signal.aborted) return;

    if (metaRes?.available) {
      setDiskVaultAvailable(true);
      setDiskVaultMeta({ count: metaRes.count, savedAt: metaRes.savedAt });
    } else {
      setDiskVaultAvailable(false);
    }

    const idbCount = Number(idbMeta?.count || 0);
    const idbTime = idbMeta?.savedAt ? Date.parse(idbMeta.savedAt) : 0;
    const diskHasData = Boolean(metaRes?.available && metaRes?.exists && metaRes.count > 0);
    const diskTime = metaRes?.savedAt ? Date.parse(metaRes.savedAt) : 0;
    const idbIsStrictlyNewer =
      idbCount > 0 &&
      Number.isFinite(idbTime) &&
      Number.isFinite(diskTime) &&
      idbTime > diskTime + 1000 &&
      idbCount >= metaRes.count;
    const preferDisk = diskHasData && !idbIsStrictlyNewer;

    const makeScaledProgress = (stageLabel, expectedTotal) => (prog) => {
      const t = Math.max(Number(prog?.total || 0), Number(expectedTotal || 0), 1);
      const d = Math.min(Number(prog?.done || 0), t);
      const scaled = 4 + Math.round((d / t) * 88); // 4% -> 92%
      reportFetchProgress(seq, scaled, stageLabel, d, t);
    };

    let loaded = [];
    let resolvedSource = 'local_indexeddb';
    let loadedSavedAt = '';
    let skippedChunks = 0;

    if (preferDisk) {
      reportFetchProgress(seq, 3, 'Loading encrypted local vault...', 0, metaRes.count);
      const diskRes = await loadEntriesFromLocalDiskVault(
        user.id,
        token,
        makeScaledProgress('Loading encrypted local vault...', metaRes.count),
        { signal: controller.signal }
      );
      if (loadSeqRef.current !== seq || controller.signal.aborted || diskRes?.aborted) return;

      if (diskRes?.ok && diskRes.entries.length > 0) {
        loaded = diskRes.entries;
        loadedSavedAt = diskRes.savedAt || metaRes.savedAt || '';
        resolvedSource = 'local_disk_vault';
        // Warm IndexedDB asynchronously for moderate datasets so initial load stays instant
        if (loaded.length <= 100000) {
          saveEntriesToIndexedDb(loaded, user.id)
            .then((mirrorRes) => {
              if (mirrorRes?.ok && loadSeqRef.current === seq) {
                setIdbBackupMeta({ count: mirrorRes.count, savedAt: mirrorRes.savedAt });
              }
            })
            .catch(() => {});
          saveEncryptedStudentCourses(loaded).catch(() => {});
        }
      } else if (idbCount > 0) {
        const idbFallback = await loadEntriesFromIndexedDb(
          user?.id,
          makeScaledProgress('Loading browser vault...', idbCount),
          { signal: controller.signal }
        );
        if (loadSeqRef.current !== seq || controller.signal.aborted || idbFallback?.aborted) return;
        loaded = idbFallback.entries || [];
        loadedSavedAt = idbFallback.savedAt || '';
        skippedChunks = idbFallback.skippedChunks || 0;
        resolvedSource = 'local_indexeddb';
      } else if (diskRes?.error) {
        setBanner({
          type: 'error',
          text: `${diskRes.error}. You can re-load your .rsbackup.json.gz file to rebuild the local disk vault.`
        });
      }
    } else if (idbCount > 0) {
      reportFetchProgress(seq, 3, 'Decrypting local vault...', 0, idbCount);
      const idbRes = await loadEntriesFromIndexedDb(
        user?.id,
        makeScaledProgress('Decrypting local vault...', idbCount),
        { signal: controller.signal }
      );
      if (loadSeqRef.current !== seq || controller.signal.aborted || idbRes?.aborted) return;

      loaded = idbRes.entries || [];
      loadedSavedAt = idbRes.savedAt || '';
      skippedChunks = idbRes.skippedChunks || 0;
      resolvedSource = 'local_indexeddb';

      if (diskHasData && (loaded.length === 0 || metaRes.count > loaded.length)) {
        const diskRes = await loadEntriesFromLocalDiskVault(
          user.id,
          token,
          makeScaledProgress('Loading encrypted local vault...', metaRes.count),
          { signal: controller.signal }
        );
        if (loadSeqRef.current !== seq || controller.signal.aborted || diskRes?.aborted) return;
        if (diskRes?.ok && diskRes.entries.length > 0) {
          loaded = diskRes.entries;
          loadedSavedAt = diskRes.savedAt || metaRes.savedAt || '';
          resolvedSource = 'local_disk_vault';
          skippedChunks = 0;
        }
      } else if (loaded.length > 0 && metaRes?.available) {
        const needsDiskSync = !metaRes.exists || metaRes.count !== loaded.length;
        if (needsDiskSync) {
          // Sync to Mac disk vault in background so initial load never stalls
          saveEntriesToLocalDiskVault(loaded, user.id, token)
            .then((syncRes) => {
              if (syncRes?.ok && loadSeqRef.current === seq) {
                setDiskVaultMeta({ count: syncRes.count, savedAt: syncRes.savedAt });
                setSyncSource('local_disk_vault');
              }
            })
            .catch(() => {});
        } else {
          resolvedSource = 'local_disk_vault';
        }
      }
    }

    if (loaded.length === 0) {
      const vaultEntries = await loadEncryptedStudentCourses();
      if (loadSeqRef.current !== seq || controller.signal.aborted) return;
      if (vaultEntries.length > 0) {
        loaded = vaultEntries;
        resolvedSource = 'encrypted_cache';
        // Upgrade older <=5k localStorage cache into persistent IndexedDB + Mac disk vault in background
        saveEntriesToIndexedDb(loaded, user?.id).catch(() => {});
        if (metaRes?.available) {
          saveEntriesToLocalDiskVault(loaded, user.id, token)
            .then((syncRes) => {
              if (syncRes?.ok && loadSeqRef.current === seq) {
                setDiskVaultMeta({ count: syncRes.count, savedAt: syncRes.savedAt });
                setSyncSource('local_disk_vault');
              }
            })
            .catch(() => {});
        }
      }
    }

    if (loaded.length > 0) {
      reportFetchProgress(seq, 96, 'Indexing student records...', loaded.length, loaded.length);
      await new Promise((resolve) => {
        if (typeof requestAnimationFrame === 'function') {
          requestAnimationFrame(() => setTimeout(resolve, 0));
        } else {
          setTimeout(resolve, 0);
        }
      });
      if (loadSeqRef.current !== seq || controller.signal.aborted) return;
    }

    if (force || !hasLocalMutationRef.current) {
      rawEntriesRef.current = loaded;
      setRawEntries(loaded);
      setSyncSource(resolvedSource);
      if (loaded.length > 0) {
        setIdbBackupMeta({ count: loaded.length, savedAt: loadedSavedAt });
        setShowDropzone(false);
      } else {
        setIdbBackupMeta(idbMeta || { count: 0, savedAt: '' });
        setShowDropzone(true);
      }
      if (skippedChunks > 0 && resolvedSource !== 'local_disk_vault') {
        setBanner({
          type: 'info',
          text: `${skippedChunks} older temporary session backup chunk(s) could not be decrypted after tab restart. Re-load your .rsbackup.json.gz file or re-upload to refresh persistent local storage.`
        });
      }
    }
    if (loadAbortRef.current === controller) {
      loadAbortRef.current = null;
    }
    setFetchProgress(null);
    setLoadingInitial(false);
  }, [user?.id, vaultReady, getSessionAccessToken, reportFetchProgress]);

  useEffect(() => {
    if (!vaultReady) return undefined;
    loadSavedEntries(false);
    return () => {
      loadSeqRef.current += 1;
      if (loadAbortRef.current) {
        loadAbortRef.current.abort();
        loadAbortRef.current = null;
      }
    };
  }, [vaultReady, loadSavedEntries]);

  const handleDownloadLocalBackupFile = async () => {
    if (rawEntriesRef.current.length === 0) return;
    setIsProcessing(true);
    try {
      await syncIndexedDbSnapshot(rawEntriesRef.current);
      const { blob, extension, count } = await buildStudentCourseBackupBlob(rawEntriesRef.current);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `student_courses_backup_${count}_rows.${extension}`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      setBanner({
        type: 'success',
        text: `Downloaded local backup (${count.toLocaleString()} rows) and updated encrypted IndexedDB vault.`
      });
    } catch (err) {
      setBanner({
        type: 'error',
        text: err?.message || 'Failed creating local backup snapshot.'
      });
    } finally {
      setIsProcessing(false);
    }
  };

  const handleLoadBackupFile = async (file) => {
    if (!file) return;
    setIsProcessing(true);
    setBanner(null);
    try {
      const parsed = await parseStudentCourseBackupBytes(file);
      hasLocalMutationRef.current = true;
      commitEntriesState(parsed.entries);
      setFilterSemester('ALL');
      setFilterTerm('ALL');
      setFilterSourceFile('ALL');
      setPage(1);
      setShowDropzone(false);
      setSyncSource(diskVaultAvailable ? 'local_disk_vault' : 'local_indexeddb');
      const snapRes = await syncIndexedDbSnapshot(parsed.entries);
      setBanner({
        type: 'success',
        text: snapRes?.diskOk
          ? `Loaded ${parsed.count.toLocaleString()} entries from local backup "${file.name}" into Encrypted Mac Disk + IndexedDB Vault.`
          : `Loaded ${parsed.count.toLocaleString()} entries from local backup "${file.name}" into encrypted IndexedDB vault.`
      });
    } catch (err) {
      setBanner({
        type: 'error',
        text: err?.message || 'Failed reading local backup file.'
      });
    } finally {
      setIsProcessing(false);
      if (backupFileInputRef.current) backupFileInputRef.current.value = '';
    }
  };

  const runSerializedMutation = (taskFn) => {
    const next = mutationQueueRef.current.then(taskFn, taskFn);
    mutationQueueRef.current = next.catch(() => {});
    return next;
  };

  const applyIncrementalAdd = (incomingEntries, summaryPrefix) =>
    runSerializedMutation(async () => {
      hasLocalMutationRef.current = true;
      const mergedRes = mergeStudentCourseEntries(rawEntriesRef.current, incomingEntries);
      commitEntriesState(mergedRes.entries);
      setFilterSemester('ALL');
      setFilterTerm('ALL');
      setFilterSourceFile('ALL');
      setPage(1);
      setIsSyncing(true);
      setSyncProgress({ done: 0, total: mergedRes.addedEntries.length || mergedRes.entries.length });

      const snapRes = await appendEntriesToIndexedDb(
        mergedRes.addedEntries,
        mergedRes.entries,
        user?.id,
        (prog) => setSyncProgress(prog)
      );
      if (snapRes?.ok) {
        setIdbBackupMeta({ count: snapRes.count, savedAt: snapRes.savedAt });
      }
      await saveEncryptedStudentCourses(mergedRes.entries);
      const diskRes = await syncDiskVaultSnapshot(mergedRes.entries);

      setIsSyncing(false);
      setSyncProgress(null);
      setSyncSource(diskRes?.ok ? 'local_disk_vault' : 'local_indexeddb');

      const detail = `${summaryPrefix}: added ${mergedRes.addedCount.toLocaleString()} new entries, skipped ${mergedRes.duplicateCount.toLocaleString()} duplicates.`;
      setBanner({
        type: snapRes?.ok || diskRes?.ok ? 'success' : 'info',
        text: diskRes?.ok
          ? `${detail} Combined total: ${mergedRes.entries.length.toLocaleString()} entries auto-saved in Persistent Local Vault (Encrypted Mac Disk + AES-256 IndexedDB).`
          : `${detail} Combined total: ${mergedRes.entries.length.toLocaleString()} entries auto-saved in Persistent Local Backup (AES-256 IndexedDB).`
      });
      setShowDropzone(false);
    });

  const applyBulkDeleteSignatures = (signaturesToDelete, summaryText, { clearAll = false } = {}) =>
    runSerializedMutation(async () => {
      hasLocalMutationRef.current = true;
      const current = rawEntriesRef.current;
      const delResult = clearAll
        ? { remaining: [], removedCount: current.length }
        : removeEntriesBySignatures(current, signaturesToDelete);

      commitEntriesState(delResult.remaining);
      setSelectedKeys([]);
      setConfirmBulkDelete(false);
      setConfirmFilteredDelete(false);
      setConfirmClearAll(false);
      setConfirmDeleteTerm(null);
      setIsSyncing(true);
      setSyncProgress(clearAll ? null : { done: 0, total: delResult.remaining.length });

      if (clearAll) {
        await clearIndexedDbBackup();
        await saveEncryptedStudentCourses([]);
        await syncDiskVaultSnapshot([]);
        pruneSheetUploadMeta([], { clearAll: true });
        setSelectedSheetsForDelete([]);
        setConfirmInlineBulkDeleteSheets(false);
        setIdbBackupMeta({ count: 0, savedAt: '' });
      } else {
        await syncIndexedDbSnapshot(delResult.remaining);
      }
      setIsSyncing(false);
      setSyncProgress(null);
      setSyncSource(diskVaultAvailable ? 'local_disk_vault' : 'local_indexeddb');
      setBanner({
        type: 'success',
        text: `${summaryText} Removed ${delResult.removedCount.toLocaleString()} entries from Local Vault (${delResult.remaining.length.toLocaleString()} remaining).`
      });

      if (delResult.remaining.length === 0) {
        setFilterTerm('ALL');
        setFilterSemester('ALL');
        setFilterSourceFile('ALL');
        setShowDropzone(true);
      }
      setPage(1);
    });

  const handleFilesSelected = async (fileList) => {
    const files = Array.from(fileList || []);
    if (files.length === 0) return;

    setIsProcessing(true);
    setBanner(null);

    try {
      const incomingAll = [];
      const uploadedNames = [];
      let processedFiles = 0;
      const skippedFiles = [];

      for (const file of files) {
        try {
          if (/\.(rsbackup\.json(\.gz)?|json\.gz)$/i.test(file.name)) {
            await handleLoadBackupFile(file);
            return;
          }
          let buf = await file.arrayBuffer();
          let entries = [];
          const isXlsxFile = /\.(xlsx|xlsm)$/i.test(file.name);

          if (isXlsxFile) {
            try {
              const streamRes = await streamExtractStudentCoursesFromXlsxBuffer(buf, file.name);
              const shouldFallbackToSheetJs =
                streamRes.fallbackRecommended || (streamRes.hasMerges && file.size < 4 * 1024 * 1024);
              if (!shouldFallbackToSheetJs) {
                entries = streamRes.entries;
              }
            } catch {
              entries = [];
            }
          }

          if (entries.length === 0) {
            let parsedWb = await parseAdmissionWideWorkbookBuffer(buf, file.name, { includeCombinedSheet: false });
            buf = null;
            entries = extractStudentCoursesFromWorkbook(parsedWb.workbook, file.name).entries;
            parsedWb = null;
          } else {
            buf = null;
          }

          if (entries.length > 0) {
            processedFiles += 1;
            uploadedNames.push(file.name);
            for (let k = 0; k < entries.length; k++) {
              incomingAll.push(entries[k]);
            }
          } else {
            skippedFiles.push(file.name);
          }
          await new Promise((resolve) => setTimeout(resolve, 0));
        } catch (err) {
          skippedFiles.push(`${file.name} (${err?.message || 'parse error'})`);
        }
      }

      if (incomingAll.length === 0) {
        setBanner({
          type: 'error',
          text:
            skippedFiles.length > 0
              ? `No matching student-course rows found in: ${skippedFiles.join(', ')}. Ensure headers include PRN, Seat Number, Course Code, and Program Term Name.`
              : 'No readable rows found in uploaded files.'
        });
        return;
      }

      const warnSuffix = skippedFiles.length > 0 ? ` (Skipped: ${skippedFiles.join(', ')})` : '';
      recordSheetUploads(uploadedNames);
      await applyIncrementalAdd(incomingAll, `Bulk imported ${processedFiles} file(s)${warnSuffix}`);
    } catch (err) {
      setBanner({
        type: 'error',
        text: err?.message || 'Failed processing uploaded spreadsheets.'
      });
    } finally {
      setIsProcessing(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const handleDrop = (e) => {
    e.preventDefault();
    setIsDragOver(false);
    if (e.dataTransfer?.files?.length) {
      handleFilesSelected(e.dataTransfer.files);
    }
  };

  const parsedPastePreview = useMemo(() => {
    if (!pasteText.trim()) return [];
    return parseDelimitedCourseText(pasteText, 'Bulk Paste');
  }, [pasteText]);

  const handleSaveBulkPaste = async () => {
    if (parsedPastePreview.length === 0) return;
    setBulkAddOpen(false);
    recordSheetUploads(['Bulk Paste']);
    await applyIncrementalAdd(parsedPastePreview, 'Bulk pasted rows');
    setPasteText('');
  };

  const handleSaveManualEntry = async (e) => {
    e.preventDefault();
    const entry = normalizeStudentCourseEntry(manualForm, 'Manual Entry');
    if (!entry.prn && !entry.seatNumber) return;
    if (!entry.courseCode && !entry.courseName) return;
    entry.entrySignature = buildEntrySignature(entry);
    setBulkAddOpen(false);
    recordSheetUploads(['Manual Entry']);
    await applyIncrementalAdd([entry], `Added course "${entry.courseCode || entry.courseName}" for ${entry.prn || entry.seatNumber}`);
    setManualForm(EMPTY_MANUAL_FORM);
  };

  const handleRemoveTerm = async (termName) => {
    const sigs = rawEntries
      .filter((e) => (e.programTermName || 'Unspecified Programme Term') === termName)
      .map((e) => e.entrySignature);
    if (filterTerm === termName) setFilterTerm('ALL');
    await applyBulkDeleteSignatures(sigs, `Deleted Programme Term "${termName}".`);
  };

  const handleBulkRemoveSelectedTerms = async () => {
    if (selectedTermsForDelete.length === 0) return;
    const termSet = new Set(selectedTermsForDelete);
    const sigs = rawEntries
      .filter((e) => termSet.has(e.programTermName || 'Unspecified Programme Term'))
      .map((e) => e.entrySignature);
    if (termSet.has(filterTerm)) setFilterTerm('ALL');
    setSelectedTermsForDelete([]);
    setTermsModalOpen(false);
    await applyBulkDeleteSignatures(sigs, `Bulk deleted ${termSet.size} Programme Term(s).`);
  };

  const applyBulkDeleteBySourceFiles = (sourceFilesToRemove = []) =>
    runSerializedMutation(async () => {
      const targets = Array.from(new Set(sourceFilesToRemove.filter((v) => v !== undefined && v !== null)));
      if (targets.length === 0) return;

      hasLocalMutationRef.current = true;
      const delResult = removeEntriesBySourceFiles(rawEntriesRef.current, targets);
      commitEntriesState(delResult.remaining);
      setSelectedKeys([]);
      setSelectedSheetsForDelete((prev) => prev.filter((name) => !targets.includes(name)));
      setConfirmDeleteSheet(null);
      setConfirmInlineBulkDeleteSheets(false);
      setConfirmBulkDelete(false);
      setConfirmFilteredDelete(false);
      if (targets.includes(filterSourceFile)) {
        setFilterSourceFile('ALL');
      }
      setIsSyncing(true);

      const label = targets.length === 1 ? `sheet "${targets[0]}"` : `${targets.length} uploaded sheets`;
      if (delResult.remaining.length === 0) {
        await clearIndexedDbBackup();
        await saveEncryptedStudentCourses([]);
        await syncDiskVaultSnapshot([]);
        pruneSheetUploadMeta([], { clearAll: true });
        setIdbBackupMeta({ count: 0, savedAt: '' });
      } else {
        pruneSheetUploadMeta(targets);
        await syncIndexedDbSnapshot(delResult.remaining);
      }
      setIsSyncing(false);
      setSyncProgress(null);
      setSyncSource(diskVaultAvailable ? 'local_disk_vault' : 'local_indexeddb');
      setBanner({
        type: 'success',
        text: `Removed ${label} from Local Vault (${delResult.removedCount.toLocaleString()} entries deleted, ${delResult.remaining.length.toLocaleString()} remaining).`
      });

      if (delResult.remaining.length === 0) {
        setFilterTerm('ALL');
        setFilterSemester('ALL');
        setFilterSourceFile('ALL');
        setShowDropzone(true);
      }
      setPage(1);
    });

  // Derived filter option lists
  const termStats = useMemo(() => {
    const map = new Map();
    for (const e of rawEntries) {
      const t = e.programTermName || 'Unspecified Programme Term';
      map.set(t, (map.get(t) || 0) + 1);
    }
    return Array.from(map.entries())
      .map(([name, count]) => ({
        name,
        badge: extractSemesterBadge(name),
        programmeShort: extractCompactProgrammeLabel(name),
        shortLabel: extractDistinctTermBadge(name),
        count,
        weight: getProgramTermSortWeight(name)
      }))
      .sort((a, b) => (a.weight !== b.weight ? a.weight - b.weight : a.name.localeCompare(b.name)));
  }, [rawEntries]);

  const semesterStats = useMemo(() => {
    const map = new Map();
    for (const t of termStats) {
      const existing = map.get(t.badge) || { badge: t.badge, termCount: 0, rowCount: 0, weight: t.weight };
      existing.termCount += 1;
      existing.rowCount += t.count;
      map.set(t.badge, existing);
    }
    return Array.from(map.values()).sort((a, b) => (a.weight !== b.weight ? a.weight - b.weight : a.badge.localeCompare(b.badge)));
  }, [termStats]);

  const sourceFileStats = useMemo(() => {
    const map = new Map();
    const termInfoCache = new Map();
    const dateStrCache = new Map();
    let seqCounter = 0;

    const getTermInfo = (termName) => {
      let info = termInfoCache.get(termName);
      if (!info) {
        const streamInfo = detectProgrammeStream(termName, rulesConfig);
        info = {
          tag: streamInfo?.tag || 'Other',
          semBadge: extractSemesterBadge(termName),
          semWeight: getProgramTermSortWeight(termName),
          distinctBadge: extractDistinctTermBadge(termName)
        };
        termInfoCache.set(termName, info);
      }
      return info;
    };

    const getImportedDayTs = (rawStr) => {
      if (!rawStr) return 0;
      const key = String(rawStr).trim().slice(0, 10);
      if (key.length < 8) return 0;
      let ts = dateStrCache.get(key);
      if (ts === undefined) {
        const parsed = Date.parse(key);
        ts = Number.isFinite(parsed) ? parsed : 0;
        dateStrCache.set(key, ts);
      }
      return ts;
    };

    for (let i = 0; i < rawEntries.length; i++) {
      const e = rawEntries[i];
      const f = e.sourceFile || 'Unspecified Upload Batch';
      let rec = map.get(f);
      if (!rec) {
        seqCounter += 1;
        rec = {
          name: f,
          seq: seqCounter,
          count: 0,
          studentKeys: new Set(),
          terms: new Set(),
          semMap: new Map(),
          streamMap: new Map(),
          latestImportedTs: 0
        };
        map.set(f, rec);
      }
      rec.count += 1;
      const prnKey = (e.prn || '').toUpperCase();
      const seatKey = (e.seatNumber || '').toUpperCase();
      const studentIdent = groupMode === 'prn_only' && prnKey ? `PRN:${prnKey}` : `PAIR:${prnKey}||${seatKey}`;
      rec.studentKeys.add(studentIdent);

      const termName = e.programTermName || '';
      if (termName) {
        rec.terms.add(termName);
        const info = getTermInfo(termName);

        let semRec = rec.semMap.get(info.semBadge);
        if (!semRec) {
          semRec = { badge: info.semBadge, weight: info.semWeight, rowCount: 0 };
          rec.semMap.set(info.semBadge, semRec);
        }
        semRec.rowCount += 1;

        let streamRec = rec.streamMap.get(info.tag);
        if (!streamRec) {
          streamRec = { tag: info.tag, rowCount: 0, students: new Set() };
          rec.streamMap.set(info.tag, streamRec);
        }
        streamRec.rowCount += 1;
        streamRec.students.add(studentIdent);
      }

      if (e.importedOn) {
        const ts = getImportedDayTs(e.importedOn);
        if (ts > rec.latestImportedTs) rec.latestImportedTs = ts;
      }
    }

    const enriched = Array.from(map.values()).map((r) => {
      const savedMeta = sheetUploadMeta?.[r.name] || null;
      const savedOrder = Number(savedMeta?.order || 0);
      const savedTs = savedMeta?.uploadedAt ? Date.parse(savedMeta.uploadedAt) : 0;
      const filenameDate = extractDateFromFilename(r.name);

      let uploadDateLabel = '—';
      let uploadDateSource = '';
      let uploadTimestamp = 0;

      if (savedMeta?.uploadedAt && Number.isFinite(savedTs) && savedTs > 0) {
        uploadDateLabel = formatSheetDate(savedMeta.uploadedAt, { withTime: true });
        uploadDateSource = 'Uploaded';
        uploadTimestamp = savedTs;
      } else if (filenameDate) {
        uploadDateLabel = formatSheetDate(filenameDate, { withTime: false });
        uploadDateSource = 'File date';
        uploadTimestamp = filenameDate.getTime();
      } else if (r.latestImportedTs > 0) {
        uploadDateLabel = formatSheetDate(new Date(r.latestImportedTs), { withTime: false });
        uploadDateSource = 'Sheet data';
        uploadTimestamp = r.latestImportedTs;
      }

      const semesters = Array.from(r.semMap.values()).sort(
        (a, b) => a.weight - b.weight || a.badge.localeCompare(b.badge)
      );
      const streams = Array.from(r.streamMap.values())
        .map((s) => ({
          tag: s.tag,
          rowCount: s.rowCount,
          studentCount: s.students.size
        }))
        .sort((a, b) => (STREAM_ORDER[a.tag] || 9) - (STREAM_ORDER[b.tag] || 9) || b.studentCount - a.studentCount);

      return {
        name: r.name,
        rawOrder: savedOrder > 0 ? savedOrder : 100000 + r.seq,
        seq: r.seq,
        count: r.count,
        studentCount: r.studentKeys.size,
        termCount: r.terms.size,
        termsSample: Array.from(r.terms).slice(0, 2).map((t) => getTermInfo(t).distinctBadge),
        semesters,
        minSemWeight: semesters.length > 0 ? semesters[0].weight : 9999,
        streams,
        streamTags: streams.map((s) => s.tag),
        uploadDateLabel,
        uploadDateSource,
        uploadTimestamp
      };
    });

    enriched.sort((a, b) => a.rawOrder - b.rawOrder || a.seq - b.seq);
    return enriched.map((item, idx) => ({ ...item, uploadOrder: idx + 1 }));
  }, [rawEntries, groupMode, sheetUploadMeta, rulesConfig]);

  const sortSheetList = useCallback(
    (list) => {
      const copy = [...list];
      if (sheetSortBy === 'upload_desc') {
        return copy.sort((a, b) => b.uploadOrder - a.uploadOrder);
      }
      if (sheetSortBy === 'semester') {
        return copy.sort(
          (a, b) => a.minSemWeight - b.minSemWeight || a.uploadOrder - b.uploadOrder
        );
      }
      if (sheetSortBy === 'rows_desc') {
        return copy.sort((a, b) => b.count - a.count || a.uploadOrder - b.uploadOrder);
      }
      return copy.sort((a, b) => a.uploadOrder - b.uploadOrder);
    },
    [sheetSortBy]
  );

  const displayedSheetStats = useMemo(() => {
    const q = sheetSearch.trim().toLowerCase();
    const filtered = sourceFileStats.filter((sf) => {
      if (sheetStreamFilter !== 'ALL' && !sf.streamTags.includes(sheetStreamFilter)) {
        return false;
      }
      if (!q) return true;
      return (
        sf.name.toLowerCase().includes(q) ||
        sf.semesters.some((s) => s.badge.toLowerCase().includes(q)) ||
        sf.streams.some((s) => s.tag.toLowerCase().includes(q)) ||
        sf.uploadDateLabel.toLowerCase().includes(q)
      );
    });
    return sortSheetList(filtered);
  }, [sourceFileStats, sheetSearch, sheetStreamFilter, sortSheetList]);

  const { facultyOptions, userTypeOptions, importTypeOptions } = useMemo(() => {
    const facSet = new Set();
    const utSet = new Set();
    const itSet = new Set();
    for (let i = 0; i < rawEntries.length; i++) {
      const e = rawEntries[i];
      if (e.faculty) facSet.add(e.faculty);
      if (e.userType) utSet.add(e.userType);
      if (e.importType) itSet.add(e.importType);
    }
    return {
      facultyOptions: Array.from(facSet).sort(),
      userTypeOptions: Array.from(utSet).sort(),
      importTypeOptions: Array.from(itSet).sort()
    };
  }, [rawEntries]);

  const entryScopedRaw = useMemo(() => {
    if (
      filterSourceFile === 'ALL' &&
      filterFaculty === 'ALL' &&
      filterUserType === 'ALL' &&
      filterImportType === 'ALL'
    ) {
      return rawEntries;
    }
    return rawEntries.filter((e) => {
      if (filterSourceFile !== 'ALL' && (e.sourceFile || 'Unspecified Upload Batch') !== filterSourceFile) return false;
      if (filterFaculty !== 'ALL' && e.faculty !== filterFaculty) return false;
      if (filterUserType !== 'ALL' && e.userType !== filterUserType) return false;
      if (filterImportType !== 'ALL' && e.importType !== filterImportType) return false;
      return true;
    });
  }, [rawEntries, filterSourceFile, filterFaculty, filterUserType, filterImportType]);

  const allStudents = useMemo(
    () => aggregateCoursesByStudent(entryScopedRaw, groupMode),
    [entryScopedRaw, groupMode]
  );

  const {
    fyugpAuditMap,
    fyugpSummaryStats,
    transferStats,
    collegeOptions,
    programmeTagCounts,
    majorSubjectOptions,
    minorSubjectOptions
  } = useMemo(() => {
    const map = new Map();
    const majorCounts = new Map();
    const minorCounts = new Map();
    const collegeCounts = new Map();
    const tagCounts = { Other: 0 };
    for (const sId of enabledStreamIds) tagCounts[sId] = 0;
    const tStats = { collegeTransfers: 0, programmeChanges: 0, anyTransfer: 0 };
    const stats = {
      exit3Eligible: 0,
      exit3Deficit: 0,
      exit3Provisional: 0,
      resultsPending: 0,
      honoursEligible: 0,
      researchEligible: 0,
      exit4Eligible: 0,
      singleMajor: 0,
      majorWithMinor: 0,
      majorWithVocationalMinor: 0,
      majorMultiDisc: 0,
      doubleMajor: 0,
      multidisciplinary: 0,
      customPathways: {},
      foundationDeficit: 0,
      missingIntern: 0,
      missingKks: 0,
      restrictionFlagged: 0,
      restrictionPermitted: 0,
      restrictionAny: 0,
      blocksExitViolation: 0,
      absentOrFailed: 0,
      overCreditCap: 0,
      underloadedSem: 0,
      overloadedSem: 0,
      paperCountMismatch: 0,
      paperCountException: 0,
      multiMinorPlanner: 0,
      fastTrack: 0,
      slowPace: 0
    };
    const customPwDefs = Array.isArray(rulesConfig?.customPathways) ? rulesConfig.customPathways : [];
    for (let k = 0; k < customPwDefs.length; k++) {
      stats.customPathways[customPwDefs[k].id] = 0;
    }
    for (let i = 0; i < allStudents.length; i++) {
      const st = allStudents[i];
      const audit = evaluateStudentFyugpEligibility(st, subjectCodeMap, collegeNameMap, rulesConfig, prnPermissionsMap);
      const aRules = audit.appliedRules || rulesConfig.baseRules;
      map.set(st.studentKey, audit);
      if (audit.courseRestrictions?.hasAnyFlag) {
        stats.restrictionAny += 1;
        if (audit.courseRestrictions.hasUnpermittedViolation) stats.restrictionFlagged += 1;
        else if (audit.courseRestrictions.hasPermittedExemption) stats.restrictionPermitted += 1;
        if (audit.courseRestrictions.blocksExitViolation) stats.blocksExitViolation += 1;
      }
      if ((audit.absentOrFailedCount || 0) > 0) stats.absentOrFailed += 1;
      if (audit.exit3Yr?.exceedsMax || audit.exit4Yr?.exceedsMax) stats.overCreditCap += 1;
      if (Array.isArray(audit.underloadedSemesters) && audit.underloadedSemesters.length > 0) stats.underloadedSem += 1;
      if (audit.overloadedSemesters.length > 0) stats.overloadedSem += 1;
      if (audit.semesterPaperStatus?.hasViolation) stats.paperCountMismatch += 1;
      if (audit.semesterPaperStatus?.hasException || audit.creditWaiverText) stats.paperCountException += 1;
      if (Array.isArray(audit.detectedMinors) && audit.detectedMinors.length >= 2) stats.multiMinorPlanner += 1;
      if (audit.exit3Yr?.fastTrackEligible || audit.exit4Yr?.fastTrackEligible) stats.fastTrack += 1;
      if (audit.exit3Yr?.slowPaceMode || audit.exit4Yr?.slowPaceMode) stats.slowPace += 1;
      if (tagCounts[audit.programmeTag] !== undefined) tagCounts[audit.programmeTag] += 1;
      else tagCounts.Other += 1;
      if (audit.exit3Yr.eligible) stats.exit3Eligible += 1;
      else stats.exit3Deficit += 1;
      if (audit.exit3Yr.provisional) stats.exit3Provisional += 1;
      if (audit.pendingCourses?.length > 0) stats.resultsPending += 1;
      if (audit.honoursEntry.eligible) stats.honoursEligible += 1;
      if (audit.honoursResearchEntry.eligible) stats.researchEligible += 1;
      if (audit.exit4Yr.eligible) stats.exit4Eligible += 1;
      if (audit.currentPathwayKey === 'singleMajor' || audit.pathways?.singleMajor?.met) stats.singleMajor += 1;
      if (audit.currentPathwayKey === 'majorWithMinor' || audit.pathways?.majorWithMinor?.met) stats.majorWithMinor += 1;
      if (audit.currentPathwayKey === 'majorWithVocationalMinor' || audit.pathways?.majorWithVocationalMinor?.met) stats.majorWithVocationalMinor += 1;
      if (audit.currentPathwayKey === 'majorWithMultipleDisciplines' || audit.pathways?.majorWithMultipleDisciplines?.met) stats.majorMultiDisc += 1;
      if (audit.currentPathwayKey === 'doubleMajor' || audit.isDoubleMajor) stats.doubleMajor += 1;
      if (audit.currentPathwayKey === 'multidisciplinary' || audit.pathways?.multidisciplinary?.met) stats.multidisciplinary += 1;
      for (let k = 0; k < customPwDefs.length; k++) {
        const cid = customPwDefs[k].id;
        if (audit.currentPathwayKey === cid || audit.pathways?.[cid]?.met) {
          stats.customPathways[cid] = (stats.customPathways[cid] || 0) + 1;
        }
      }
      if (audit.foundationTotal < aRules.FOUNDATION_TOTAL_CREDITS) stats.foundationDeficit += 1;
      if (aRules.INTERNSHIP_REQUIRED !== false && audit.internshipCredits < aRules.INTERNSHIP_CREDITS) stats.missingIntern += 1;
      if (audit.allMandatory3YrMet === false) stats.missingKks += 1;

      const tInfo = audit.transferInfo;
      if (tInfo) {
        if (tInfo.hasCollegeTransfer) tStats.collegeTransfers += 1;
        if (tInfo.hasProgrammeChange) tStats.programmeChanges += 1;
        if (tInfo.hasAnyTransfer) tStats.anyTransfer += 1;
        for (let c = 0; c < tInfo.distinctColleges.length; c++) {
          const col = tInfo.distinctColleges[c];
          if (!col?.code) continue;
          const rec = collegeCounts.get(col.code) || { code: col.code, name: col.name, label: col.label, count: 0 };
          rec.count += 1;
          collegeCounts.set(col.code, rec);
        }
      }

      if (audit.detectedMajor && audit.detectedMajor.subjectCode && audit.detectedMajor.subjectCode !== '-') {
        const key = audit.detectedMajor.subjectCode;
        const rec = majorCounts.get(key) || { code: key, label: audit.detectedMajor.subjectLabel, count: 0 };
        rec.count += 1;
        majorCounts.set(key, rec);
      }
      if (audit.isDoubleMajor && audit.majorB && audit.majorB.subjectCode !== '-') {
        const key = audit.majorB.subjectCode;
        const rec = majorCounts.get(key) || { code: key, label: audit.majorB.subjectLabel, count: 0 };
        rec.count += 1;
        majorCounts.set(key, rec);
      } else if (Array.isArray(audit.detectedMinors)) {
        for (let m = 0; m < audit.detectedMinors.length; m++) {
          const min = audit.detectedMinors[m];
          if (!min || !min.subjectCode || min.subjectCode === '-') continue;
          const rec = minorCounts.get(min.subjectCode) || { code: min.subjectCode, label: min.subjectLabel, count: 0 };
          rec.count += 1;
          minorCounts.set(min.subjectCode, rec);
        }
      }
    }
    const sortByCount = (a, b) => b.count - a.count || a.code.localeCompare(b.code);
    return {
      fyugpAuditMap: map,
      fyugpSummaryStats: stats,
      transferStats: tStats,
      collegeOptions: Array.from(collegeCounts.values()).sort(sortByCount),
      programmeTagCounts: tagCounts,
      majorSubjectOptions: Array.from(majorCounts.values()).sort(sortByCount),
      minorSubjectOptions: Array.from(minorCounts.values()).sort(sortByCount)
    };
  }, [allStudents, subjectCodeMap, collegeNameMap, rulesConfig, prnPermissionsMap, enabledStreamIds]);

  const filteredStudents = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const list = allStudents.filter((st) => {
      if (filterSemester !== 'ALL' && !st.termsBreakdown.some((tb) => tb.semesterBadge === filterSemester)) {
        return false;
      }
      if (filterTerm !== 'ALL' && !st.programTerms.includes(filterTerm)) return false;
      if (multiTermOnly && st.totalTerms < 2) return false;
      if (multiSeatOnly && st.seatNumbers.length < 2) return false;
      if (
        filterProgrammeTag !== 'ALL' ||
        filterTransfer !== 'ALL' ||
        filterCollege !== 'ALL' ||
        filterEligibility !== 'ALL' ||
        filterMajorSubject !== 'ALL' ||
        filterMinorSubject !== 'ALL'
      ) {
        const audit = fyugpAuditMap.get(st.studentKey);
        if (!audit) return false;
        if (filterProgrammeTag !== 'ALL' && audit.programmeTag !== filterProgrammeTag) return false;
        if (filterTransfer === 'college_transfer' && !audit.transferInfo?.hasCollegeTransfer) return false;
        if (filterTransfer === 'programme_change' && !audit.transferInfo?.hasProgrammeChange) return false;
        if (filterTransfer === 'any_transfer' && !audit.transferInfo?.hasAnyTransfer) return false;
        if (
          filterCollege !== 'ALL' &&
          !audit.transferInfo?.distinctColleges?.some((c) => c.code === filterCollege)
        ) {
          return false;
        }
        if (filterEligibility === 'exit3_eligible' && !audit.exit3Yr.eligible) return false;
        if (filterEligibility === 'exit3_deficit' && audit.exit3Yr.eligible) return false;
        if (filterEligibility === 'exit3_provisional' && !audit.exit3Yr.provisional) return false;
        if (filterEligibility === 'results_pending' && !(audit.pendingCourses?.length > 0)) return false;
        if (filterEligibility === 'honours_eligible' && !audit.honoursEntry.eligible) return false;
        if (filterEligibility === 'research_eligible' && !audit.honoursResearchEntry.eligible) return false;
        if (filterEligibility === 'exit4_eligible' && !audit.exit4Yr.eligible) return false;
        if (filterEligibility === 'single_major' && audit.currentPathwayKey !== 'singleMajor' && !audit.pathways?.singleMajor?.met) return false;
        if (filterEligibility === 'major_with_minor' && audit.currentPathwayKey !== 'majorWithMinor' && !audit.pathways?.majorWithMinor?.met) return false;
        if (filterEligibility === 'major_vocational_minor' && audit.currentPathwayKey !== 'majorWithVocationalMinor' && !audit.pathways?.majorWithVocationalMinor?.met) return false;
        if (filterEligibility === 'major_multi_disc' && audit.currentPathwayKey !== 'majorWithMultipleDisciplines' && !audit.pathways?.majorWithMultipleDisciplines?.met) return false;
        if (filterEligibility === 'double_major' && audit.currentPathwayKey !== 'doubleMajor' && !audit.isDoubleMajor) return false;
        if (filterEligibility === 'multidisciplinary' && audit.currentPathwayKey !== 'multidisciplinary' && !audit.pathways?.multidisciplinary?.met) return false;
        if (filterEligibility.startsWith('custom_pw:')) {
          const cid = filterEligibility.slice('custom_pw:'.length);
          if (audit.currentPathwayKey !== cid && !audit.pathways?.[cid]?.met) return false;
        }
        const aRules = audit.appliedRules || rulesConfig.baseRules;
        if (filterEligibility === 'foundation_deficit' && audit.foundationTotal >= aRules.FOUNDATION_TOTAL_CREDITS) return false;
        if (filterEligibility === 'missing_intern' && (aRules.INTERNSHIP_REQUIRED === false || audit.internshipCredits >= aRules.INTERNSHIP_CREDITS)) return false;
        if (filterEligibility === 'missing_kks' && audit.allMandatory3YrMet !== false) return false;
        if (filterEligibility === 'restriction_flagged' && !audit.courseRestrictions?.hasUnpermittedViolation) return false;
        if (filterEligibility === 'restriction_permitted' && !audit.courseRestrictions?.hasPermittedExemption) return false;
        if (filterEligibility === 'restriction_any' && !audit.courseRestrictions?.hasAnyFlag) return false;
        if (filterEligibility === 'blocks_exit_violation' && !audit.courseRestrictions?.blocksExitViolation) return false;
        if (filterEligibility === 'absent_or_failed' && !((audit.absentOrFailedCount || 0) > 0)) return false;
        if (filterEligibility === 'over_credit_cap' && !(audit.exit3Yr?.exceedsMax || audit.exit4Yr?.exceedsMax)) return false;
        if (filterEligibility === 'underloaded_sem' && !(Array.isArray(audit.underloadedSemesters) && audit.underloadedSemesters.length > 0)) return false;
        if (filterEligibility === 'overloaded_sem' && !(audit.overloadedSemesters?.length > 0)) return false;
        if (filterEligibility === 'paper_count_exception' && !audit.semesterPaperStatus?.hasException && !audit.creditWaiverText) return false;
        if (filterEligibility === 'paper_count_mismatch' && !audit.semesterPaperStatus?.hasViolation) return false;
        if (filterEligibility === 'multi_minor_planner' && !(Array.isArray(audit.detectedMinors) && audit.detectedMinors.length >= 2)) return false;
        if (filterEligibility === 'fast_track' && !(audit.exit3Yr?.fastTrackEligible || audit.exit4Yr?.fastTrackEligible)) return false;
        if (filterEligibility === 'slow_pace' && !(audit.exit3Yr?.slowPaceMode || audit.exit4Yr?.slowPaceMode)) return false;

        if (filterMajorSubject !== 'ALL') {
          const matchesMajorA = audit.detectedMajor?.subjectCode === filterMajorSubject;
          const matchesMajorB = audit.isDoubleMajor && audit.majorB?.subjectCode === filterMajorSubject;
          if (!matchesMajorA && !matchesMajorB) return false;
        }
        if (filterMinorSubject !== 'ALL') {
          const matchesMinor =
            Array.isArray(audit.detectedMinors) &&
            audit.detectedMinors.some((m) => m.subjectCode === filterMinorSubject);
          if (!matchesMinor) return false;
        }
      }
      if (!q) return true;
      if (st.prn.toLowerCase().includes(q)) return true;
      if (st.seatNumbers.some((s) => s.toLowerCase().includes(q))) return true;
      if (st.faculties.some((f) => f.toLowerCase().includes(q))) return true;
      if (st.adecNames.some((a) => a.toLowerCase().includes(q))) return true;
      const qAudit = fyugpAuditMap.get(st.studentKey);
      if (qAudit?.transferInfo?.distinctColleges?.some((c) => c.label.toLowerCase().includes(q))) return true;
      if (qAudit?.detectedMajor?.subjectLabel?.toLowerCase().includes(q)) return true;
      return st.courses.some(
        (c) =>
          c.courseCode.toLowerCase().includes(q) ||
          c.courseName.toLowerCase().includes(q) ||
          c.programTermName.toLowerCase().includes(q) ||
          c.latestBundleNumber.toLowerCase().includes(q) ||
          c.entries.some(
            (en) =>
              en.userName.toLowerCase().includes(q) ||
              en.bundleNumber.toLowerCase().includes(q)
          )
      );
    });

    if (sortBy === 'terms_desc') {
      return [...list].sort((a, b) => (b.totalTerms !== a.totalTerms ? b.totalTerms - a.totalTerms : b.totalCourses - a.totalCourses));
    }
    if (sortBy === 'courses_desc') {
      return [...list].sort((a, b) => (b.totalCourses !== a.totalCourses ? b.totalCourses - a.totalCourses : b.totalTerms - a.totalTerms));
    }
    if (sortBy === 'credits_desc') {
      return [...list].sort((a, b) => {
        const ca = fyugpAuditMap.get(a.studentKey)?.totalCredits || 0;
        const cb = fyugpAuditMap.get(b.studentKey)?.totalCredits || 0;
        return cb !== ca ? cb - ca : b.totalCourses - a.totalCourses;
      });
    }
    return list;
  }, [allStudents, fyugpAuditMap, filterSemester, filterTerm, filterProgrammeTag, filterTransfer, filterCollege, filterEligibility, filterMajorSubject, filterMinorSubject, multiTermOnly, multiSeatOnly, searchQuery, sortBy, rulesConfig.baseRules]);

  const selectedStudent = useMemo(
    () => (selectedStudentKey ? allStudents.find((s) => s.studentKey === selectedStudentKey) || null : null),
    [allStudents, selectedStudentKey]
  );

  const selectedStudentAudit = useMemo(
    () => (selectedStudent ? fyugpAuditMap.get(selectedStudent.studentKey) || evaluateStudentFyugpEligibility(selectedStudent, subjectCodeMap, collegeNameMap, rulesConfig) : null),
    [selectedStudent, fyugpAuditMap, subjectCodeMap, collegeNameMap, rulesConfig]
  );

  const selectedStudentRules = useMemo(
    () => selectedStudentAudit?.appliedRules || rulesConfig.baseRules,
    [selectedStudentAudit, rulesConfig.baseRules]
  );

  const selectedStudentTermsAudited = useMemo(() => {
    if (!selectedStudent || !Array.isArray(selectedStudent.termsBreakdown)) return [];
    const seen = new Set();
    const streamTag = selectedStudentAudit?.programmeTag || '';
    return selectedStudent.termsBreakdown.map((term) => {
      let termCountedCredits = 0;
      const coursesAudited = (Array.isArray(term.courses) ? term.courses : []).map((course) => {
        const cleanCode = normalizeFyugpCourseCode(course.courseCode);
        const dedupeKey = cleanCode
          ? `CODE:${cleanCode}`
          : `NAME:${String(course.courseName || '').trim().toUpperCase()}||${String(course.programTermName || term.programTermName || '').trim().toUpperCase()}`;
        const isRepeat = seen.has(dedupeKey);
        if (!isRepeat) seen.add(dedupeKey);
        const cInfo = classifyFyugpCourse(
          { ...course, programTermName: course.programTermName || term.programTermName || '' },
          subjectCodeMap,
          rulesConfig,
          streamTag
        );
        const countedCredits = isRepeat || isNotPassed(selectedStudentAudit, course) ? 0 : cInfo.credits;
        termCountedCredits += countedCredits;
        return { course, cInfo, isRepeat, countedCredits };
      });
      return {
        ...term,
        coursesAudited,
        countedCredits: termCountedCredits
      };
    });
  }, [selectedStudent, selectedStudentAudit, subjectCodeMap, rulesConfig]);

  const selectedStudentChecklist = useMemo(() => {
    if (!selectedStudentAudit) return [];
    const a = selectedStudentAudit;
    const ar = selectedStudentRules;
    const fCats = Array.isArray(a.foundationCategories) ? a.foundationCategories : [];
    const internReq = ar.INTERNSHIP_REQUIRED !== false;
    const internDueSem = a.internshipDueBySemester ?? 5;
    const sem16Diff = Math.max(0, ar.EXIT_3YR_MIN_CREDITS - a.sem1to6Credits);
    const foundDiff = a.exitPlanner?.foundationNeededTotal ?? Math.max(0, ar.FOUNDATION_TOTAL_CREDITS - a.foundationTotal);
    const internDiff = internReq ? Math.max(0, ar.INTERNSHIP_CREDITS - a.internshipCredits) : 0;
    const discDiff = Math.max(0, ar.DISCIPLINE_3YR_MIN_CREDITS - a.totalDisciplineCredits);
    const sem18Diff = Math.max(0, ar.EXIT_4YR_MIN_CREDITS - a.totalCredits);

    const foundReqParts = fCats.map((fc) => `${fc.code} ${fc.minCredits}`).join(' · ');
    const foundEarnParts = fCats.map((fc) => `${fc.code} ${a.foundationCredits?.[fc.code] ?? 0}`).join(' · ');
    const internCodesLabel = Array.isArray(a.internshipCourses)
      ? a.internshipCourses.map((c) => c.courseCode).filter(Boolean).join(', ')
      : '';
    const internMarksLabel = a.internshipMarksSummary?.hasMarks
      ? `${a.internshipMarksSummary.obtained}/${a.internshipMarksSummary.max} marks`
      : '';
    const internExtras = [internCodesLabel, internMarksLabel].filter(Boolean).join(' · ');

    const rows = [
      {
        key: 'sem1to6',
        label: 'Total Sem 1–6 Credits (3-Yr Exit)',
        required: `≥ ${ar.EXIT_3YR_MIN_CREDITS} cr (Max ${ar.EXIT_3YR_MAX_CREDITS})`,
        earned: a.sem1to6ExtraCredits > 0
          ? `${a.sem1to6Credits} cr (${a.sem1to6EffectiveRequiredCredits} req + ${a.sem1to6ExtraCredits} extra)`
          : `${a.sem1to6Credits} cr`,
        status: a.exit3Yr.exceedsMax ? 'exceeds' : sem16Diff === 0 ? 'met' : 'need',
        statusText: a.exit3Yr.exceedsMax ? `Exceeds Max ${ar.EXIT_3YR_MAX_CREDITS}` : sem16Diff === 0 ? 'Met ✓' : `Need +${sem16Diff} cr`
      },
      {
        key: 'foundation',
        label: 'General Foundation Total',
        required: `≥ ${ar.FOUNDATION_TOTAL_CREDITS} cr${foundReqParts ? ` (${foundReqParts})` : ''}`,
        earned: a.foundationExtraCredits > 0
          ? `${a.foundationRequiredEarned}/${ar.FOUNDATION_TOTAL_CREDITS} req cr (+${a.foundationExtraCredits} extra · ${a.foundationTotal} total)${foundEarnParts ? ` (${foundEarnParts})` : ''}`
          : `${a.foundationTotal} cr${foundEarnParts ? ` (${foundEarnParts})` : ''}`,
        status: foundDiff === 0 && a.foundationTotal >= ar.FOUNDATION_TOTAL_CREDITS ? 'met' : 'need',
        statusText: foundDiff === 0 && a.foundationTotal >= ar.FOUNDATION_TOTAL_CREDITS ? 'Met ✓' : `Need +${foundDiff} cr`
      }
    ];

    // Dynamic Mandatory Course Rules (0..N — NOT fixed to KKS or MDC!)
    const mandList = Array.isArray(a.mandatoryStatus) ? a.mandatoryStatus : [];
    for (let i = 0; i < mandList.length; i++) {
      const ms = mandList[i];
      const catScope = ms.allowedCategories?.length ? ms.allowedCategories.join('/') : 'Any category';
      const exitScope = ms.appliesToExit === 'exit4Yr' ? '4-Yr Exit' : ms.appliesToExit === 'both' ? '3-Yr & 4-Yr' : '3-Yr Exit';
      rows.push({
        key: `mand_${ms.id}`,
        label: ms.name,
        required: ms.exempt
          ? `Exempt (${a.programmeTag} override)`
          : `≥ ${ms.minCourses} in ${catScope} · ${exitScope}${ms.targetSemester > 0 ? ` (Sem ${ms.targetSemester})` : ''}${ms.clauseLabel ? ` · ${ms.clauseLabel}` : ''}`,
        earned: ms.matchedCourses?.length
          ? ms.matchedCourses.map((c) => c.courseCode || c.courseName).filter(Boolean).join(', ')
          : 'Not detected',
        status: ms.exempt ? 'exempt' : ms.met ? 'met' : 'need',
        statusText: ms.exempt ? 'Exempt ✓' : ms.met ? 'Met ✓' : `Need ${ms.neededCourses}`
      });
    }

    rows.push(
      {
        key: 'internship',
        label: 'Internship',
        required: internReq
          ? `${ar.INTERNSHIP_CREDITS} cr / ${ar.INTERNSHIP_MAX_MARKS} marks (${internDueSem > 0 ? `by Sem ${internDueSem}` : 'any semester'})`
          : `Exempt (${a.programmeTag} override)`,
        earned: internExtras ? `${a.internshipCredits} cr (${internExtras})` : `${a.internshipCredits} cr`,
        status: !internReq
          ? 'exempt'
          : internDiff === 0 && (!a.internshipDeadlineStrict || a.internshipCompletedBySem5)
            ? 'met'
            : 'need',
        statusText: !internReq
          ? 'Exempt ✓'
          : internDiff > 0
            ? `Need +${internDiff} cr`
            : a.internshipDeadlineStrict && !a.internshipCompletedBySem5
              ? `Late (after Sem ${internDueSem})`
              : 'Met ✓'
      },
      {
        key: 'discipline',
        label: 'Discipline Pathway',
        required: `≥ ${ar.DISCIPLINE_3YR_MIN_CREDITS} cr + Pathway met`,
        earned: `${a.totalDisciplineCredits} cr (${a.detectedPathway})`,
        status: discDiff === 0 && a.isPathwayCompleted ? 'met' : 'need',
        statusText: discDiff === 0 && a.isPathwayCompleted ? 'Met ✓' : discDiff > 0 ? `Need +${discDiff} cr` : 'Pathway Pending'
      }
    );

    if (ar.ENABLE_4YR_EXIT !== false) {
      rows.push({
        key: 'exit4yr',
        label: '4-Year UG Exit (Sem 1–8)',
        required: `≥ ${ar.EXIT_4YR_MIN_CREDITS} cr (Sem 7–8 ≥ ${ar.EXIT_4YR_SEM78_CREDITS} cr · Max ${ar.EXIT_4YR_MAX_CREDITS})`,
        earned: `${a.totalCredits} cr (Sem 7–8: ${a.sem7to8Credits} cr)`,
        status: a.exit4Yr.exceedsMax ? 'exceeds' : a.exit4Yr.eligible ? 'met' : 'need',
        statusText: a.exit4Yr.exceedsMax ? `Exceeds Max ${ar.EXIT_4YR_MAX_CREDITS}` : a.exit4Yr.eligible ? 'Eligible ✓' : a.exit4Yr.provisional ? 'Provisional' : sem18Diff > 0 ? `Need +${sem18Diff} cr` : '3-Yr Exit Pending'
      });
    }

    if (ar.ENABLE_RESEARCH_ENTRY !== false) {
      rows.push({
        key: 'research',
        label: `4th-Year Honours w/ Research (${a.honoursResearchEntry?.ruleLabel || 'Clause 3.10'})`,
        required: `≥ ${ar.RESEARCH_MIN_PERCENT}% & CGPA ≥ ${ar.RESEARCH_MIN_CGPA} + 3-Yr Exit`,
        earned: a.cumulativePercent !== null ? formatScore(a) : 'Marks not available',
        status: a.estimatedCgpa === null || (a.cgpaProvisional && a.honoursResearchEntry.clause3_10Met) ? 'pending' : a.honoursResearchEntry.clause3_10Met ? 'met' : 'need',
        statusText: a.estimatedCgpa === null ? 'Pending Marks' : a.cgpaProvisional && a.honoursResearchEntry.clause3_10Met ? 'Provisional' : a.honoursResearchEntry.clause3_10Met ? 'Score Met ✓' : 'Below Threshold'
      });
    }

    return rows;
  }, [selectedStudentAudit, selectedStudentRules]);

  const totalPages = Math.max(1, Math.ceil(filteredStudents.length / pageSize));
  const safePage = Math.min(page, totalPages);
  const pagedStudents = useMemo(() => {
    const start = (safePage - 1) * pageSize;
    return filteredStudents.slice(start, start + pageSize);
  }, [filteredStudents, safePage, pageSize]);

  const totalUniqueSelections = useMemo(
    () => allStudents.reduce((sum, st) => sum + st.totalCourses, 0),
    [allStudents]
  );

  const dataQuality = useMemo(
    () => analyzeStudentCourseQuality(rawEntries),
    [rawEntries]
  );

  const largeMergedClusters = useMemo(() => {
    // Only flag genuinely abnormal clusters (blank PRN merges or >250 rows / >120 unique courses for one student),
    // because normal multi-semester students with Practical + CE + ESE + Examiner/Moderator rows can legitimately reach 80-120 rows.
    const heavy = allStudents.filter(
      (st) => st.totalEntries > 250 || st.totalCourses > 120 || (!st.prn && st.totalEntries > 80)
    );
    heavy.sort((a, b) => b.totalEntries - a.totalEntries);
    return heavy.slice(0, 4);
  }, [allStudents]);

  const handlePurgeTruncatedIds = async () => {
    const sigs = rawEntries
      .filter((e) => isScientificOrMaskedId(e.prn) || isScientificOrMaskedId(e.seatNumber))
      .map((e) => e.entrySignature);
    if (sigs.length === 0) return;
    await applyBulkDeleteSignatures(
      sigs,
      'Purged truncated scientific-notation PRN/Seat rows. Please re-upload your Excel (.xlsx/.xls) file.'
    );
    setShowDropzone(true);
  };

  // Bulk selection helpers
  const selectedKeySet = useMemo(() => new Set(selectedKeys), [selectedKeys]);
  const selectedStudentObjects = useMemo(
    () => allStudents.filter((s) => selectedKeySet.has(s.studentKey)),
    [allStudents, selectedKeySet]
  );
  const selectedSignatures = useMemo(() => {
    const sigs = [];
    for (const st of selectedStudentObjects) {
      for (const c of st.courses) {
        for (const en of c.entries) {
          if (en.entrySignature) sigs.push(en.entrySignature);
        }
      }
    }
    return sigs;
  }, [selectedStudentObjects]);

  const filteredSignatures = useMemo(() => {
    const sigs = [];
    for (const st of filteredStudents) {
      for (const c of st.courses) {
        for (const en of c.entries) {
          if (en.entrySignature) sigs.push(en.entrySignature);
        }
      }
    }
    return sigs;
  }, [filteredStudents]);

  const toggleSelectStudent = (studentKey) => {
    setConfirmBulkDelete(false);
    setSelectedKeys((prev) =>
      prev.includes(studentKey) ? prev.filter((k) => k !== studentKey) : [...prev, studentKey]
    );
  };

  const toggleSelectPage = () => {
    const pageKeys = pagedStudents.map((s) => s.studentKey);
    const allSelected = pageKeys.length > 0 && pageKeys.every((k) => selectedKeySet.has(k));
    setConfirmBulkDelete(false);
    if (allSelected) {
      setSelectedKeys((prev) => prev.filter((k) => !pageKeys.includes(k)));
    } else {
      setSelectedKeys((prev) => Array.from(new Set([...prev, ...pageKeys])));
    }
  };

  const handleBulkDeleteSelectedStudents = async () => {
    if (selectedSignatures.length === 0) return;
    await applyBulkDeleteSignatures(
      selectedSignatures,
      `Bulk deleted ${selectedStudentObjects.length} student(s).`
    );
  };

  const handleBulkDeleteFiltered = async () => {
    if (filteredSignatures.length === 0) return;
    await applyBulkDeleteSignatures(
      filteredSignatures,
      `Bulk deleted ${filteredStudents.length} filtered student(s).`
    );
  };

  const handleExportWorkbook = (
    targetStudents = filteredStudents,
    targetEntries = null,
    filePrefix = 'Student_Aggregated_Courses'
  ) => {
    if (!Array.isArray(targetStudents) || targetStudents.length === 0) {
      setBanner({ type: 'error', text: 'No students match the current filter to export.' });
      return;
    }
    if (isExporting) return;
    setIsExporting('workbook');
    setBanner({
      type: 'info',
      text: `Preparing Excel export for ${targetStudents.length.toLocaleString()} student(s)...`
    });
    setTimeout(() => {
      try {
        let scopedEntries = Array.isArray(targetEntries) ? targetEntries : null;
        if (!scopedEntries) {
          if (targetStudents.length >= allStudents.length) {
            scopedEntries = entryScopedRaw;
          } else {
            const keySet = new Set(targetStudents.map((s) => s.studentKey));
            const prnSet = new Set(targetStudents.map((s) => String(s.prn || '').trim().toUpperCase()).filter(Boolean));
            scopedEntries = entryScopedRaw.filter((en) => {
              const ep = String(en.prn || '').trim().toUpperCase();
              return (ep && prnSet.has(ep)) || (en.studentKey && keySet.has(en.studentKey));
            });
          }
        }
        const omittedRaw = scopedEntries.length > DEFAULT_MAX_RAW_DETAIL_ROWS;
        const wb = buildAggregatedStudentWorkbook(targetStudents, scopedEntries, {
          includeFyugpAudit: true,
          collegeMap: collegeNameMap,
          subjectMap: subjectCodeMap,
          rulesConfig,
          prnPermissionsMap,
          auditMap: fyugpAuditMap,
          maxRawDetailRows: DEFAULT_MAX_RAW_DETAIL_ROWS
        });
        const stamp = new Date().toISOString().slice(0, 10);
        const filename = `${filePrefix}_${stamp}.xlsx`;
        triggerWorkbookDownload(wb, filename);
        setBanner({
          type: 'success',
          text: omittedRaw
            ? `Downloaded "${filename}" (${targetStudents.length.toLocaleString()} students). Raw sheet (${scopedEntries.length.toLocaleString()} rows) was replaced by a notice sheet to prevent browser/Excel row overflow — filter by semester/sheet/college to export raw rows.`
            : `Downloaded "${filename}" (${targetStudents.length.toLocaleString()} student${targetStudents.length === 1 ? '' : 's'}, ${scopedEntries.length.toLocaleString()} raw entries).`
        });
      } catch (err) {
        console.error('Excel export failed:', err);
        setBanner({
          type: 'error',
          text: `Excel export failed: ${err?.message || 'Dataset too large for single workbook.'} Try using FYUGP Reports (fast summary) or filtering by semester/college first.`
        });
      } finally {
        setIsExporting(null);
      }
    }, 20);
  };

  const handleDownloadFyugpReport = (reportKey, reportTitle, fileSlug, studentsOverride = null) => {
    if (isExporting) return;
    setIsExporting(reportKey);
    setBanner({
      type: 'info',
      text: `Generating "${reportTitle}"...`
    });
    setTimeout(() => {
      try {
        const stamp = new Date().toISOString().slice(0, 10);
        const filename = `${fileSlug}_${stamp}.xlsx`;

        if (reportKey === 'college_summary') {
          const wb = buildFyugpCollegeSummaryWorkbook(allStudents, {
            reportTitle,
            collegeMap: collegeNameMap,
            subjectMap: subjectCodeMap,
            auditMap: fyugpAuditMap,
            rulesConfig,
            prnPermissionsMap
          });
          triggerWorkbookDownload(wb, filename);
          setBanner({
            type: 'success',
            text: `Downloaded "${reportTitle}" (${allStudents.length.toLocaleString()} students summarized by college).`
          });
          return;
        }

        if (reportKey === 'subject_summary') {
          const wb = buildFyugpSubjectSummaryWorkbook(allStudents, {
            reportTitle,
            collegeMap: collegeNameMap,
            subjectMap: subjectCodeMap,
            auditMap: fyugpAuditMap,
            rulesConfig,
            prnPermissionsMap
          });
          triggerWorkbookDownload(wb, filename);
          setBanner({
            type: 'success',
            text: `Downloaded "${reportTitle}" (${allStudents.length.toLocaleString()} students summarized by major subject).`
          });
          return;
        }

        let subset = Array.isArray(studentsOverride) ? studentsOverride : allStudents;
        if (Array.isArray(studentsOverride)) {
          subset = studentsOverride;
        } else if (reportKey === 'current_filtered') {
          subset = filteredStudents;
        } else if (reportKey.startsWith('stream:')) {
          const targetStream = reportKey.slice('stream:'.length);
          subset = allStudents.filter((st) => fyugpAuditMap.get(st.studentKey)?.programmeTag === targetStream);
        } else if (reportKey !== 'all_students') {
          subset = allStudents.filter((st) => {
            const audit = fyugpAuditMap.get(st.studentKey);
            if (!audit) return false;
            const aRules = audit.appliedRules || rulesConfig.baseRules;
            if (reportKey === 'missing_kks') return audit.allMandatory3YrMet === false;
            if (reportKey === 'restriction_flagged') return Boolean(audit.courseRestrictions?.hasUnpermittedViolation);
            if (reportKey === 'restriction_permitted') return Boolean(audit.courseRestrictions?.hasPermittedExemption);
            if (reportKey === 'restriction_any') return Boolean(audit.courseRestrictions?.hasAnyFlag);
            if (reportKey === 'blocks_exit_violation') return Boolean(audit.courseRestrictions?.blocksExitViolation);
            if (reportKey === 'absent_or_failed') return (audit.absentOrFailedCount || 0) > 0;
            if (reportKey === 'over_credit_cap') return Boolean(audit.exit3Yr?.exceedsMax || audit.exit4Yr?.exceedsMax);
            if (reportKey === 'underloaded_sem') return Array.isArray(audit.underloadedSemesters) && audit.underloadedSemesters.length > 0;
            if (reportKey === 'overloaded_sem') return audit.overloadedSemesters?.length > 0;
            if (reportKey === 'paper_count_exception') return Boolean(audit.semesterPaperStatus?.hasException || audit.creditWaiverText);
            if (reportKey === 'paper_count_mismatch') return Boolean(audit.semesterPaperStatus?.hasViolation);
            if (reportKey === 'multi_minor_planner') return Array.isArray(audit.detectedMinors) && audit.detectedMinors.length >= 2;
            if (reportKey === 'fast_track') return Boolean(audit.exit3Yr?.fastTrackEligible || audit.exit4Yr?.fastTrackEligible);
            if (reportKey === 'slow_pace') return Boolean(audit.exit3Yr?.slowPaceMode || audit.exit4Yr?.slowPaceMode);
            if (reportKey === 'missing_intern') return aRules.INTERNSHIP_REQUIRED !== false && audit.internshipCredits < aRules.INTERNSHIP_CREDITS;
            if (reportKey === 'foundation_deficit') return audit.foundationTotal < aRules.FOUNDATION_TOTAL_CREDITS;
            if (reportKey === 'exit3_eligible') return audit.exit3Yr.eligible;
            if (reportKey === 'exit3_deficit') return !audit.exit3Yr.eligible;
            if (reportKey === 'exit3_provisional') return audit.exit3Yr.provisional;
            if (reportKey === 'results_pending') return audit.pendingCourses?.length > 0;
            if (reportKey === 'honours_eligible') return audit.honoursEntry.eligible;
            if (reportKey === 'research_eligible') return audit.honoursResearchEntry.eligible;
            if (reportKey === 'exit4_eligible') return audit.exit4Yr.eligible;
            if (reportKey === 'single_major') return audit.currentPathwayKey === 'singleMajor' || Boolean(audit.pathways?.singleMajor?.met);
            if (reportKey === 'major_with_minor') return audit.currentPathwayKey === 'majorWithMinor' || Boolean(audit.pathways?.majorWithMinor?.met);
            if (reportKey === 'major_vocational_minor') return audit.currentPathwayKey === 'majorWithVocationalMinor' || Boolean(audit.pathways?.majorWithVocationalMinor?.met);
            if (reportKey === 'major_multi_disc') return audit.currentPathwayKey === 'majorWithMultipleDisciplines' || Boolean(audit.pathways?.majorWithMultipleDisciplines?.met);
            if (reportKey === 'double_major') return audit.currentPathwayKey === 'doubleMajor' || audit.isDoubleMajor;
            if (reportKey === 'multidisciplinary') return audit.currentPathwayKey === 'multidisciplinary' || Boolean(audit.pathways?.multidisciplinary?.met);
            if (reportKey.startsWith('custom_pw:')) {
              const cid = reportKey.slice('custom_pw:'.length);
              return audit.currentPathwayKey === cid || Boolean(audit.pathways?.[cid]?.met);
            }
            if (reportKey === 'college_transfer') return Boolean(audit.transferInfo?.hasCollegeTransfer);
            if (reportKey === 'programme_change') return Boolean(audit.transferInfo?.hasProgrammeChange);
            return true;
          });
        }

        const wb = buildFyugpAuditReportWorkbook(subset, {
          reportTitle,
          collegeMap: collegeNameMap,
          subjectMap: subjectCodeMap,
          auditMap: fyugpAuditMap,
          rulesConfig,
          prnPermissionsMap,
          includeAggregates: reportKey === 'all_students' && !Array.isArray(studentsOverride)
        });
        triggerWorkbookDownload(wb, filename);
        setBanner({
          type: 'success',
          text: `Downloaded "${reportTitle}" (${subset.length.toLocaleString()} student${subset.length === 1 ? '' : 's'}).`
        });
      } catch (err) {
        console.error('FYUGP report export failed:', err);
        setBanner({
          type: 'error',
          text: `Failed to export "${reportTitle}": ${err?.message || 'Unexpected error.'}`
        });
      } finally {
        setIsExporting(null);
      }
    }, 20);
  };

  const toggleExpandCard = (studentKey) => {
    setExpandedCards((prev) => ({ ...prev, [studentKey]: !prev[studentKey] }));
  };

  const computeProgressPct = (prog) => {
    if (!prog) return null;
    if (typeof prog.pct === 'number' && Number.isFinite(prog.pct)) {
      return Math.min(100, Math.max(0, Math.round(prog.pct)));
    }
    if (!Number.isFinite(prog.total) || prog.total <= 0) return null;
    const raw = Math.round((Number(prog.done || 0) / Number(prog.total)) * 100);
    return Math.min(100, Math.max(0, raw));
  };

  const fetchProgressPct = computeProgressPct(fetchProgress);
  const vaultRingCircumference = 238.76;

  const storagePillInfo = useMemo(() => {
    if (loadingInitial) {
      const pct = computeProgressPct(fetchProgress);
      const label = pct !== null ? `Loading Vault · ${pct}%` : 'Loading Vault...';
      const title =
        fetchProgress && fetchProgress.total > 0
          ? `Loading local vault: ${pct}% (${fetchProgress.done.toLocaleString()} / ~${fetchProgress.total.toLocaleString()} records)`
          : 'Decrypting and loading local vault...';
      return {
        label,
        tone: '#0284c7',
        bg: 'rgba(2, 132, 199, 0.12)',
        progressPct: pct,
        isActiveProgress: true,
        title
      };
    }
    if (isSyncing) {
      const pct = computeProgressPct(syncProgress);
      const label = pct !== null ? `Saving Vault · ${pct}%` : 'Saving Vault...';
      const title =
        syncProgress && syncProgress.total > 0
          ? `Saving local vault: ${pct}% (${syncProgress.done.toLocaleString()} / ${syncProgress.total.toLocaleString()} records)`
          : 'Encrypting and saving local vault...';
      return {
        label,
        tone: '#d97706',
        bg: 'rgba(245, 158, 11, 0.12)',
        progressPct: pct,
        isActiveProgress: true,
        title
      };
    }
    if (syncSource === 'encrypted_cache') {
      return {
        label: 'AES-256 Local Vault (Offline)',
        tone: '#0284c7',
        bg: 'rgba(2, 132, 199, 0.12)',
        progressPct: null,
        isActiveProgress: false,
        title: ''
      };
    }
    if (diskVaultAvailable || syncSource === 'local_disk_vault') {
      return {
        label: 'Encrypted Mac Disk + IndexedDB Vault (Local Only)',
        tone: '#059669',
        bg: 'rgba(16, 185, 129, 0.13)',
        progressPct: null,
        isActiveProgress: false,
        title: ''
      };
    }
    return {
      label: 'Local IndexedDB Vault (Supabase Disconnected)',
      tone: '#7c3aed',
      bg: 'rgba(124, 58, 237, 0.12)',
      progressPct: null,
      isActiveProgress: false,
      title: ''
    };
  }, [loadingInitial, fetchProgress, isSyncing, syncProgress, syncSource, diskVaultAvailable]);

  const activeFilterCount = [
    searchQuery.trim() !== '',
    filterSemester !== 'ALL',
    filterTerm !== 'ALL',
    filterSourceFile !== 'ALL',
    filterProgrammeTag !== 'ALL',
    filterTransfer !== 'ALL',
    filterCollege !== 'ALL',
    filterEligibility !== 'ALL',
    filterMajorSubject !== 'ALL',
    filterMinorSubject !== 'ALL',
    filterFaculty !== 'ALL',
    filterUserType !== 'ALL',
    filterImportType !== 'ALL',
    multiTermOnly,
    multiSeatOnly
  ].filter(Boolean).length;

  const clearAllFilters = () => {
    setSearchQuery('');
    setFilterSemester('ALL');
    setFilterTerm('ALL');
    setFilterSourceFile('ALL');
    setFilterProgrammeTag('ALL');
    setFilterTransfer('ALL');
    setFilterCollege('ALL');
    setFilterEligibility('ALL');
    setFilterMajorSubject('ALL');
    setFilterMinorSubject('ALL');
    setFilterFaculty('ALL');
    setFilterUserType('ALL');
    setFilterImportType('ALL');
    setMultiTermOnly(false);
    setMultiSeatOnly(false);
    setPage(1);
  };

  const allPageSelected = pagedStudents.length > 0 && pagedStudents.every((s) => selectedKeySet.has(s.studentKey));
  const visibleSheetNames = displayedSheetStats.map((s) => s.name);
  const allVisibleSheetsSelected =
    visibleSheetNames.length > 0 && visibleSheetNames.every((n) => selectedSheetsForDelete.includes(n));
  const sheetStreamChoices = ['ALL', ...enabledStreamIds, 'Other'];

  return (
    <div style={styles.page}>
      {/* Top Sticky Bar */}
      <header className="og-glass-nav" style={{ ...styles.header, backgroundColor: 'var(--glass-nav)' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '12px', flexWrap: 'wrap' }}>
          <button type="button" className="og-back-btn" onClick={() => navigate('/')}>
            <ArrowLeft size={14} /> Portal
          </button>
          <div style={{
            width: '38px',
            height: '38px',
            borderRadius: '10px',
            backgroundColor: 'var(--accent-soft)',
            color: 'var(--accent-glow, var(--accent))',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center'
          }}>
            <GraduationCap size={20} />
          </div>
          <div>
            <h1 style={{ margin: 0, fontSize: '18px', fontWeight: 800, letterSpacing: '-0.02em' }}>
              Student Course Selection &amp; Mark Aggregator
            </h1>
            <p style={{ margin: '2px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
              {diskVaultAvailable
                ? 'Auto-synced to Encrypted Mac Disk Vault + Browser IndexedDB (Supabase Disconnected) • Indexed by PRN & Seat Number'
                : 'Stored locally in Encrypted IndexedDB Vault & portable .rsbackup.json.gz snapshots (Supabase Disconnected) • Indexed by PRN & Seat Number'}
            </p>
          </div>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
          <input
            ref={backupFileInputRef}
            type="file"
            accept=".gz,.json,.rsbackup"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) handleLoadBackupFile(f);
            }}
            style={{ display: 'none' }}
          />

          <span
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: '7px',
              padding: '5px 10px',
              borderRadius: '999px',
              fontSize: '11.5px',
              fontWeight: 700,
              backgroundColor: storagePillInfo.bg,
              color: storagePillInfo.tone,
              fontVariantNumeric: storagePillInfo.isActiveProgress ? 'tabular-nums' : undefined
            }}
            title={
              storagePillInfo.title ||
              'All student course records in this module are stored locally in AES-256 encrypted local vault (Supabase disconnected)'
            }
          >
            <HardDrive size={12} />
            <span>{storagePillInfo.label}</span>
            {storagePillInfo.isActiveProgress && (
              <span
                aria-hidden="true"
                style={{
                  position: 'relative',
                  width: '52px',
                  height: '6px',
                  borderRadius: '999px',
                  backgroundColor: 'rgba(148, 163, 184, 0.28)',
                  overflow: 'hidden',
                  flexShrink: 0
                }}
              >
                {storagePillInfo.progressPct !== null ? (
                  <span
                    key="pill-det"
                    style={{
                      display: 'block',
                      height: '100%',
                      width: `${storagePillInfo.progressPct}%`,
                      borderRadius: '999px',
                      backgroundColor: storagePillInfo.tone,
                      transition: 'width 120ms linear'
                    }}
                  />
                ) : (
                  <span
                    key="pill-indet"
                    className="og-progress-indeterminate"
                    style={{ backgroundColor: storagePillInfo.tone }}
                  />
                )}
              </span>
            )}
          </span>

          <button
            type="button"
            style={styles.btn}
            onClick={() => backupFileInputRef.current?.click()}
            title="Load a previously exported .rsbackup.json.gz local backup snapshot (~1s load)"
          >
            <HardDrive size={14} /> Load Backup
          </button>

          {rawEntries.length > 0 && (
            <button
              type="button"
              style={styles.btn}
              onClick={handleDownloadLocalBackupFile}
              title={`Save ${rawEntries.length.toLocaleString()} entries as a compact local backup file (.rsbackup.json.gz) + IndexedDB`}
            >
              <Download size={14} /> Save Backup
            </button>
          )}

          <button
            type="button"
            style={styles.btn}
            onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.studentCourseSelections)}
            title="Download sample 20-column template with 3 sample rows & column guide"
          >
            <FileSpreadsheet size={14} /> Template (.xlsx)
          </button>

          <button
            type="button"
            style={styles.btn}
            onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.courseSelectionOnly)}
            title="Small template to upload the courses students selected (e.g. Semester 6), before marks are available"
          >
            <FileSpreadsheet size={14} /> Course Selection Template
          </button>

          <button
            type="button"
            style={styles.btn}
            onClick={() => setBulkAddOpen(true)}
            title="Paste multiple rows directly from Excel or add an individual student course entry"
          >
            <Plus size={14} /> Bulk Paste / Quick Add
          </button>

          <button
            type="button"
            style={styles.btn}
            onClick={() => setShowDropzone((prev) => !prev)}
          >
            <UploadCloud size={14} /> {showDropzone ? 'Hide Uploader' : 'Bulk Upload Files'}
          </button>

          <button
            type="button"
            style={{ ...styles.btn, borderColor: '#0d9488', color: 'var(--teal-ink)', backgroundColor: 'var(--teal-soft)' }}
            onClick={() => setRulesModalOpen(true)}
            title={`Active Profile: ${rulesConfig?.universityName || 'Kannur University'} — ${rulesConfig?.schemeName || ''}`}
          >
            <SlidersHorizontal size={14} /> Rules: {rulesConfig?.universityName || 'Kannur University'}
          </button>

          <button
            type="button"
            style={{
              ...styles.btn,
              borderColor: prnPermissions.length > 0 ? 'var(--success)' : 'var(--rose-ink)',
              color: prnPermissions.length > 0 ? 'var(--success-ink)' : 'var(--rose-ink)',
              backgroundColor: prnPermissions.length > 0 ? 'var(--success-soft)' : 'var(--rose-soft)'
            }}
            onClick={() => openPermissionModalForStudent()}
            title="Manage PRN-level University permissions/exemptions for restricted programme-paper combinations (stored encrypted locally)"
          >
            <ShieldCheck size={14} /> PRN Permissions ({prnPermissions.length})
          </button>

          {allStudents.length > 0 && (
            <button
              type="button"
              style={{ ...styles.btn, borderColor: 'var(--accent)', color: 'var(--info-ink)', backgroundColor: 'var(--info-soft)' }}
              onClick={() => setReportsModalOpen(true)}
              title="Download targeted FYUGP reports (Missing KKS, Multidisciplinary Degree, Double Major, College Transfers, etc.)"
            >
              <FileSpreadsheet size={14} /> FYUGP Reports
            </button>
          )}

          {filteredStudents.length > 0 && (
            <button
              type="button"
              disabled={Boolean(isExporting)}
              style={{ ...styles.primaryBtn, opacity: isExporting ? 0.65 : 1 }}
              onClick={() => handleExportWorkbook()}
            >
              <Download size={14} />{' '}
              {isExporting === 'workbook'
                ? 'Exporting...'
                : `Export Excel (${filteredStudents.length.toLocaleString()})`}
            </button>
          )}

          <ThemeToggle />
        </div>
      </header>

      <main style={styles.main}>
        {/* Scientific / Truncated ID or Abnormal Clustering Diagnostic Banner */}
        {(dataQuality.truncatedIdCount > 0 || largeMergedClusters.length > 0) && (
          <div style={{
            padding: '13px 16px',
            borderRadius: '11px',
            border: '1px solid rgba(245, 158, 11, 0.45)',
            backgroundColor: 'rgba(245, 158, 11, 0.12)',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            gap: '12px',
            flexWrap: 'wrap',
            fontSize: '12.5px',
            color: 'var(--warning-ink)'
          }}>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '5px', flex: '1 1 420px' }}>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', fontWeight: 700 }}>
                <AlertCircle size={17} style={{ flexShrink: 0 }} />
                {dataQuality.truncatedIdCount > 0
                  ? `${dataQuality.truncatedIdCount.toLocaleString()} entries have scientific-notation or masked PRN/Seat values (e.g. "${dataQuality.sampleTruncatedId}").`
                  : `${largeMergedClusters.length} student key(s) have unusually large row counts (250+ rows or blank PRN), which may indicate missing or truncated IDs.`}
              </span>
              {largeMergedClusters.length > 0 && (
                <div style={{ fontSize: '11.5px', paddingLeft: '25px' }}>
                  Largest merged groups:{' '}
                  {largeMergedClusters.map((c, idx) => (
                    <span key={c.studentKey}>
                      {idx > 0 ? ' | ' : ''}
                      <code>PRN={c.prn || 'BLANK'}</code>, <code>Seat={c.seatNumbers.join(',') || 'BLANK'}</code> ({c.totalEntries.toLocaleString()} rows)
                    </span>
                  ))}
                  {dataQuality.missingPrnCount > 0 && ` | Missing PRN rows: ${dataQuality.missingPrnCount.toLocaleString()}`}
                </div>
              )}
              <div style={{ fontSize: '11.5px', paddingLeft: '25px', opacity: 0.9 }}>
                If this came from an earlier upload (or a CSV saved with scientific notation), clear saved data and upload the original <code>.xlsx</code> / <code>.xls</code> file.
              </div>
            </div>

            <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
              {dataQuality.truncatedIdCount > 0 && (
                <button type="button" style={{ ...styles.dangerBtn, padding: '6px 12px', fontSize: '12px' }} onClick={handlePurgeTruncatedIds}>
                  <Trash2 size={13} /> Purge Truncated &amp; Re-Upload
                </button>
              )}
              <button
                type="button"
                style={{ ...styles.btn, padding: '6px 12px', fontSize: '12px', color: '#dc2626', borderColor: 'rgba(220,38,38,0.4)' }}
                onClick={async () => {
                  await applyBulkDeleteSignatures([], 'Cleared old saved rows.', { clearAll: true });
                  setShowDropzone(true);
                }}
              >
                <Trash2 size={13} /> Clear Saved &amp; Re-Upload
              </button>
            </div>
          </div>
        )}

        {/* Status Banner */}
        {banner && (
          <div style={{
            padding: '11px 15px',
            borderRadius: '11px',
            fontSize: '13px',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            gap: '10px',
            backgroundColor:
              banner.type === 'error'
                ? 'rgba(239, 68, 68, 0.11)'
                : banner.type === 'success'
                  ? 'rgba(16, 185, 129, 0.11)'
                  : 'rgba(2, 132, 199, 0.11)',
            border: `1px solid ${
              banner.type === 'error'
                ? 'rgba(239, 68, 68, 0.32)'
                : banner.type === 'success'
                  ? 'rgba(16, 185, 129, 0.32)'
                  : 'rgba(2, 132, 199, 0.32)'
            }`,
            color:
              banner.type === 'error'
                ? '#dc2626'
                : banner.type === 'success'
                  ? '#059669'
                  : '#0284c7'
          }}>
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', fontWeight: 600 }}>
              {banner.type === 'error' ? <AlertCircle size={16} /> : <CheckCircle2 size={16} />}
              {banner.text}
            </span>
            <button
              type="button"
              onClick={() => setBanner(null)}
              style={{ background: 'none', border: 'none', color: 'inherit', cursor: 'pointer', padding: '2px' }}
            >
              <X size={15} />
            </button>
          </div>
        )}

        {/* Drag-and-Drop Multi-Term Uploader */}
        {showDropzone && (
          <section
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragOver(true);
            }}
            onDragLeave={() => setIsDragOver(false)}
            onDrop={handleDrop}
            onClick={() => !isProcessing && fileInputRef.current?.click()}
            style={{
              ...styles.card,
              border: `2px dashed ${isDragOver ? 'var(--accent)' : 'var(--line)'}`,
              backgroundColor: isDragOver ? 'var(--accent-soft)' : 'var(--panel)',
              padding: '24px',
              textAlign: 'center',
              cursor: isProcessing ? 'wait' : 'pointer',
              transition: 'border-color 0.2s, background-color 0.2s'
            }}
          >
            <input
              ref={fileInputRef}
              type="file"
              multiple
              accept=".xlsx,.xls,.csv,.zip,.gz,.json"
              onChange={(e) => handleFilesSelected(e.target.files)}
              style={{ display: 'none' }}
            />
            <div style={{
              width: '48px',
              height: '48px',
              borderRadius: '14px',
              backgroundColor: 'var(--accent-soft)',
              color: 'var(--accent-glow, var(--accent))',
              display: 'inline-flex',
              alignItems: 'center',
              justifyContent: 'center',
              marginBottom: '10px'
            }}>
              <UploadCloud size={24} />
            </div>
            <h2 style={{ margin: '0 0 6px 0', fontSize: '15.5px', fontWeight: 800 }}>
              {isProcessing
                ? 'Parsing, Merging & Saving...'
                : 'Drag & Drop Programme Term Files (.xlsx, .xls, .csv, .zip) or Backup (.rsbackup.json.gz)'}
            </h2>
            <p style={{ margin: '0 auto', maxWidth: '760px', fontSize: '12.5px', color: 'var(--muted)', lineHeight: 1.55 }}>
              Upload files incrementally or in bulk. Records are deduplicated against{' '}
              <strong>PRN</strong> &amp; <strong>Seat Number</strong> and stored strictly locally in your{' '}
              <strong>Encrypted IndexedDB Vault (zero Supabase upload)</strong>. Use <strong>Save Backup</strong> to export a portable snapshot.
            </p>
          </section>
        )}

        {/* KPI Cards */}
        <section style={styles.kpiGrid}>
          <div
            onClick={() => { setFilterTransfer('ALL'); setFilterEligibility('ALL'); setFilterProgrammeTag('ALL'); setFilterCollege('ALL'); setPage(1); }}
            style={{
              ...styles.kpiCard,
              cursor: 'pointer',
              borderColor: filterTransfer === 'ALL' && filterEligibility === 'ALL' ? 'var(--accent)' : 'var(--line)'
            }}
            title="Click to show all students"
          >
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: 'var(--muted)', letterSpacing: '0.04em' }}>
                Students Indexed
              </div>
              <div style={{ fontSize: '25px', fontWeight: 800, marginTop: '4px' }}>
                {allStudents.length.toLocaleString()}
              </div>
              <div style={{ fontSize: '11px', color: 'var(--muted)', marginTop: '2px' }}>
                {collegeOptions.length} College{collegeOptions.length === 1 ? '' : 's'} · {termStats.length} Terms
              </div>
            </div>
            <div style={{ padding: '10px', borderRadius: '11px', backgroundColor: 'rgba(99, 102, 241, 0.12)', color: '#6366f1' }}>
              <Users size={20} />
            </div>
          </div>

          <div
            onClick={() => { setFilterTransfer(filterTransfer === 'college_transfer' ? 'ALL' : 'college_transfer'); setPage(1); }}
            style={{
              ...styles.kpiCard,
              cursor: 'pointer',
              borderColor: filterTransfer === 'college_transfer' ? '#d97706' : 'var(--line)',
              backgroundColor: filterTransfer === 'college_transfer' ? 'rgba(245, 158, 11, 0.08)' : 'var(--panel)'
            }}
            title="Click to filter students with College Transfers (Seat Number college code changed)"
          >
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: 'var(--muted)', letterSpacing: '0.04em' }}>
                College Transfers
              </div>
              <div style={{ fontSize: '25px', fontWeight: 800, marginTop: '4px', color: transferStats.collegeTransfers > 0 ? '#b45309' : 'var(--ink)' }}>
                {transferStats.collegeTransfers.toLocaleString()}
              </div>
              <div style={{ fontSize: '11px', color: 'var(--muted)', marginTop: '2px' }}>
                Detected via Seat Code (e.g. SS → PP)
              </div>
            </div>
            <div style={{ padding: '10px', borderRadius: '11px', backgroundColor: 'rgba(245, 158, 11, 0.14)', color: '#d97706' }}>
              <Building2 size={20} />
            </div>
          </div>

          <div
            onClick={() => { setFilterTransfer(filterTransfer === 'programme_change' ? 'ALL' : 'programme_change'); setPage(1); }}
            style={{
              ...styles.kpiCard,
              cursor: 'pointer',
              borderColor: filterTransfer === 'programme_change' ? '#be123c' : 'var(--line)',
              backgroundColor: filterTransfer === 'programme_change' ? 'rgba(225, 29, 72, 0.08)' : 'var(--panel)'
            }}
            title="Click to filter students with Programme Changes (Seat Number subject code changed)"
          >
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: 'var(--muted)', letterSpacing: '0.04em' }}>
                Programme Changes
              </div>
              <div style={{ fontSize: '25px', fontWeight: 800, marginTop: '4px', color: transferStats.programmeChanges > 0 ? '#be123c' : 'var(--ink)' }}>
                {transferStats.programmeChanges.toLocaleString()}
              </div>
              <div style={{ fontSize: '11px', color: 'var(--muted)', marginTop: '2px' }}>
                Detected via Seat Subject (e.g. CHE → MBG)
              </div>
            </div>
            <div style={{ padding: '10px', borderRadius: '11px', backgroundColor: 'rgba(225, 29, 72, 0.12)', color: 'var(--rose-ink)' }}>
              <ArrowRightLeft size={20} />
            </div>
          </div>

          <div
            onClick={() => { setFilterEligibility(filterEligibility === 'exit3_eligible' ? 'ALL' : 'exit3_eligible'); setPage(1); }}
            style={{
              ...styles.kpiCard,
              cursor: 'pointer',
              borderColor: filterEligibility === 'exit3_eligible' ? '#059669' : 'var(--line)',
              backgroundColor: filterEligibility === 'exit3_eligible' ? 'rgba(16, 185, 129, 0.08)' : 'var(--panel)'
            }}
            title="Click to filter students eligible for 3-Year UG Exit (133 cr)"
          >
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: 'var(--muted)', letterSpacing: '0.04em' }}>
                3-Yr Exit / Honours Ready
              </div>
              <div style={{ fontSize: '25px', fontWeight: 800, marginTop: '4px', color: '#059669' }}>
                {fyugpSummaryStats.exit3Eligible.toLocaleString()}
              </div>
              <div style={{ fontSize: '11px', color: 'var(--muted)', marginTop: '2px' }}>
                Research ≥75%: {fyugpSummaryStats.researchEligible.toLocaleString()}
              </div>
            </div>
            <div style={{ padding: '10px', borderRadius: '11px', backgroundColor: 'rgba(16, 185, 129, 0.12)', color: '#059669' }}>
              <GraduationCap size={20} />
            </div>
          </div>

          <div style={styles.kpiCard}>
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: 'var(--muted)', letterSpacing: '0.04em' }}>
                Courses &amp; Vault Entries
              </div>
              <div style={{ fontSize: '25px', fontWeight: 800, marginTop: '4px' }}>
                {totalUniqueSelections.toLocaleString()}
              </div>
              <div style={{ fontSize: '11px', color: 'var(--muted)', marginTop: '2px' }}>
                {rawEntries.length.toLocaleString()} raw rows in Local Vault
              </div>
            </div>
            <div style={{ padding: '10px', borderRadius: '11px', backgroundColor: 'rgba(2, 132, 199, 0.12)', color: '#0284c7' }}>
              <Database size={20} />
            </div>
          </div>
        </section>

        {/* Compact Saved Semesters & Vault Batch Bar */}
        {termStats.length > 0 && (
          <section style={{ ...styles.card, padding: '10px 14px' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
              <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap', alignItems: 'center' }}>
                <span style={{ fontSize: '11.5px', fontWeight: 700, color: 'var(--muted)', marginRight: '2px' }}>Semesters:</span>
                <button
                  type="button"
                  onClick={() => { setFilterSemester('ALL'); setFilterTerm('ALL'); setPage(1); }}
                  style={{
                    ...styles.btn,
                    padding: '4px 10px',
                    fontSize: '11.5px',
                    borderRadius: '999px',
                    backgroundColor: filterSemester === 'ALL' && filterTerm === 'ALL' ? 'var(--accent)' : 'var(--bg)',
                    color: filterSemester === 'ALL' && filterTerm === 'ALL' ? '#ffffff' : 'var(--ink)',
                    borderColor: filterSemester === 'ALL' && filterTerm === 'ALL' ? 'var(--accent)' : 'var(--line)'
                  }}
                >
                  All ({semesterStats.length})
                </button>
                {semesterStats.map((sem) => {
                  const active = filterSemester === sem.badge && filterTerm === 'ALL';
                  return (
                    <button
                      key={sem.badge}
                      type="button"
                      onClick={() => {
                        setFilterSemester(active ? 'ALL' : sem.badge);
                        setFilterTerm('ALL');
                        setPage(1);
                      }}
                      style={{
                        ...styles.btn,
                        padding: '4px 10px',
                        fontSize: '11.5px',
                        borderRadius: '999px',
                        backgroundColor: active ? 'var(--accent)' : 'var(--bg)',
                        color: active ? '#ffffff' : 'var(--ink)',
                        borderColor: active ? 'var(--accent)' : 'var(--line)'
                      }}
                      title={`${sem.badge}: ${sem.termCount} programme(s), ${sem.rowCount.toLocaleString()} rows`}
                    >
                      {sem.badge} ({sem.termCount})
                    </button>
                  );
                })}
              </div>

              <div style={{ display: 'flex', gap: '6px', alignItems: 'center', flexWrap: 'wrap' }}>
                {sourceFileStats.length > 0 && (
                  <button
                    type="button"
                    style={{
                      ...styles.btn,
                      padding: '5px 10px',
                      fontSize: '11.5px',
                      backgroundColor: showSheetsStrip || filterSourceFile !== 'ALL' ? 'var(--accent-soft)' : 'var(--bg)',
                      borderColor: showSheetsStrip || filterSourceFile !== 'ALL' ? 'var(--accent)' : 'var(--line)'
                    }}
                    onClick={() => setShowSheetsStrip((v) => !v)}
                  >
                    <FileSpreadsheet size={12} /> Sheets ({sourceFileStats.length}) {showSheetsStrip ? '▴' : '▾'}
                  </button>
                )}
                <button
                  type="button"
                  style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }}
                  onClick={() => setTermsModalOpen(true)}
                >
                  <Layers size={12} /> Terms ({termStats.length})
                </button>
                <button type="button" style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }} onClick={() => loadSavedEntries(true)} title="Reload Local Vault">
                  <RefreshCw size={12} />
                </button>
                {confirmClearAll ? (
                  <div style={{ display: 'inline-flex', gap: '5px', alignItems: 'center' }}>
                    <button
                      type="button"
                      onClick={() => applyBulkDeleteSignatures([], 'Cleared all records.', { clearAll: true })}
                      style={{ ...styles.dangerBtn, padding: '4px 9px', fontSize: '11px' }}
                    >
                      Confirm Clear All
                    </button>
                    <button
                      type="button"
                      onClick={() => setConfirmClearAll(false)}
                      style={{ ...styles.btn, padding: '4px 9px', fontSize: '11px' }}
                    >
                      Cancel
                    </button>
                  </div>
                ) : (
                  <button
                    type="button"
                    onClick={() => setConfirmClearAll(true)}
                    style={{ ...styles.btn, padding: '5px 9px', fontSize: '11.5px', color: '#dc2626' }}
                    title="Clear all saved records from Local Vault"
                  >
                    <Trash2 size={12} />
                  </button>
                )}
              </div>
            </div>

            {showSheetsStrip && sourceFileStats.length > 0 && (
                <div style={{ marginTop: '12px', paddingTop: '12px', borderTop: '1px solid var(--line)', display: 'flex', flexDirection: 'column', gap: '10px' }}>
                  {/* Controls toolbar */}
                  <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center', justifyContent: 'space-between' }}>
                    <div style={{ display: 'flex', gap: '7px', flexWrap: 'wrap', alignItems: 'center' }}>
                      <div style={{ position: 'relative' }}>
                        <Search size={13} style={{ position: 'absolute', left: '9px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                        <input
                          type="text"
                          value={sheetSearch}
                          onChange={(e) => setSheetSearch(e.target.value)}
                          placeholder="Search sheet, semester, stream..."
                          aria-label="Search uploaded sheets"
                          style={{ ...styles.input, padding: '5px 10px 5px 28px', fontSize: '11.5px', width: '215px' }}
                        />
                      </div>

                      <div style={{ display: 'inline-flex', gap: '4px', alignItems: 'center', flexWrap: 'wrap' }}>
                        {sheetStreamChoices.map((tag) => {
                          const isActive = sheetStreamFilter === tag;
                          const tagColors = tag === 'ALL' ? null : getProgrammeTagStyle(tag, rulesConfig);
                          return (
                            <button
                              key={tag}
                              type="button"
                              onClick={() => setSheetStreamFilter(tag)}
                              style={{
                                border: `1px solid ${isActive ? (tagColors?.border || 'var(--accent)') : 'var(--line)'}`,
                                backgroundColor: isActive ? (tagColors?.bg || 'var(--accent-soft)') : 'var(--bg)',
                                color: isActive ? (tagColors?.color || 'var(--accent-glow, var(--accent))') : 'var(--muted)',
                                borderRadius: '999px',
                                padding: '4px 9px',
                                fontSize: '11px',
                                fontWeight: isActive ? 700 : 600,
                                cursor: 'pointer'
                              }}
                            >
                              {tag === 'ALL' ? 'All Streams' : tag}
                            </button>
                          );
                        })}
                      </div>

                      <select
                        value={sheetSortBy}
                        onChange={(e) => setSheetSortBy(e.target.value)}
                        aria-label="Sort uploaded sheets"
                        style={{ ...styles.input, padding: '5px 8px', fontSize: '11.5px' }}
                      >
                        <option value="upload_asc">Order: Upload (#1 → #N)</option>
                        <option value="upload_desc">Latest Uploaded First</option>
                        <option value="semester">Semester Order</option>
                        <option value="rows_desc">Most Rows First</option>
                      </select>

                      <select
                        value={filterTerm}
                        onChange={(e) => {
                          setFilterTerm(e.target.value);
                          setFilterSemester('ALL');
                          setPage(1);
                        }}
                        aria-label="Filter by specific Programme Term Name"
                        style={{ ...styles.input, padding: '5px 8px', fontSize: '11.5px', maxWidth: '240px' }}
                      >
                        <option value="ALL">Specific Term: All ({termStats.length})</option>
                        {termStats.map((t) => (
                          <option key={t.name} value={t.name}>
                            {t.shortLabel} ({t.count.toLocaleString()})
                          </option>
                        ))}
                      </select>
                    </div>

                    <div style={{ display: 'flex', gap: '7px', flexWrap: 'wrap', alignItems: 'center' }}>
                      {filterSourceFile !== 'ALL' && (
                        <button
                          type="button"
                          onClick={() => { setFilterSourceFile('ALL'); setPage(1); }}
                          style={{
                            ...styles.btn,
                            padding: '4px 10px',
                            fontSize: '11.5px',
                            borderColor: 'var(--accent)',
                            backgroundColor: 'var(--accent-soft)',
                            color: 'var(--accent-glow, var(--accent))'
                          }}
                        >
                          Reset Sheet Filter <X size={12} />
                        </button>
                      )}
                      <button
                        type="button"
                        style={{ ...styles.btn, padding: '4px 10px', fontSize: '11.5px' }}
                        onClick={() => setSheetsModalOpen(true)}
                      >
                        <Layers size={12} /> Full Manager
                      </button>
                    </div>
                  </div>

                  {/* Selection action bar */}
                  {selectedSheetsForDelete.length > 0 && (
                    <div
                      style={{
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center',
                        flexWrap: 'wrap',
                        gap: '8px',
                        padding: '8px 12px',
                        borderRadius: '10px',
                        border: '1px solid rgba(220, 38, 38, 0.3)',
                        backgroundColor: 'rgba(220, 38, 38, 0.08)'
                      }}
                    >
                      <span style={{ fontSize: '12px', fontWeight: 700, color: '#dc2626' }}>
                        {selectedSheetsForDelete.length} sheet(s) selected for removal
                      </span>
                      <div style={{ display: 'flex', gap: '7px', alignItems: 'center', flexWrap: 'wrap' }}>
                        {!confirmInlineBulkDeleteSheets ? (
                          <button
                            type="button"
                            style={{ ...styles.dangerBtn, padding: '5px 11px', fontSize: '11.5px' }}
                            onClick={() => setConfirmInlineBulkDeleteSheets(true)}
                          >
                            <Trash2 size={12} /> Remove Selected ({selectedSheetsForDelete.length})
                          </button>
                        ) : (
                          <>
                            <button
                              type="button"
                              style={{ ...styles.dangerBtn, padding: '5px 11px', fontSize: '11.5px' }}
                              onClick={() => applyBulkDeleteBySourceFiles([...selectedSheetsForDelete])}
                            >
                              Confirm Remove {selectedSheetsForDelete.length} Sheet(s)
                            </button>
                            <button
                              type="button"
                              style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }}
                              onClick={() => setConfirmInlineBulkDeleteSheets(false)}
                            >
                              Cancel
                            </button>
                          </>
                        )}
                        <button
                          type="button"
                          style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }}
                          onClick={() => {
                            setSelectedSheetsForDelete([]);
                            setConfirmInlineBulkDeleteSheets(false);
                          }}
                        >
                          Clear Selection
                        </button>
                      </div>
                    </div>
                  )}

                  {/* Structured Sheets Table */}
                  <div
                    style={{
                      border: '1px solid var(--line)',
                      borderRadius: '11px',
                      overflow: 'auto',
                      maxHeight: '340px',
                      backgroundColor: 'var(--bg)'
                    }}
                  >
                    <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px', textAlign: 'left' }}>
                      <thead style={{ position: 'sticky', top: 0, zIndex: 2, backgroundColor: 'var(--panel)', borderBottom: '1px solid var(--line)' }}>
                        <tr>
                          <th style={{ padding: '8px 10px', width: '34px' }}>
                            <button
                              type="button"
                              aria-label={allVisibleSheetsSelected ? 'Deselect all visible sheets' : 'Select all visible sheets'}
                              onClick={() => {
                                setConfirmInlineBulkDeleteSheets(false);
                                setSelectedSheetsForDelete(
                                  allVisibleSheetsSelected
                                    ? selectedSheetsForDelete.filter((n) => !visibleSheetNames.includes(n))
                                    : Array.from(new Set([...selectedSheetsForDelete, ...visibleSheetNames]))
                                );
                              }}
                              style={{ background: 'none', border: 'none', padding: 0, cursor: 'pointer', display: 'flex', color: allVisibleSheetsSelected ? 'var(--accent)' : 'var(--muted)' }}
                            >
                              {allVisibleSheetsSelected ? <CheckSquare size={15} /> : <Square size={15} />}
                            </button>
                          </th>
                          <th style={{ padding: '8px 8px', width: '48px', fontSize: '11px', fontWeight: 700, color: 'var(--muted)', textTransform: 'uppercase' }}>#</th>
                          <th style={{ padding: '8px 10px', fontSize: '11px', fontWeight: 700, color: 'var(--muted)', textTransform: 'uppercase' }}>Uploaded Sheet / File</th>
                          <th style={{ padding: '8px 10px', fontSize: '11px', fontWeight: 700, color: 'var(--muted)', textTransform: 'uppercase' }}>Stream (FYUGP / FYIMP / SLL)</th>
                          <th style={{ padding: '8px 10px', fontSize: '11px', fontWeight: 700, color: 'var(--muted)', textTransform: 'uppercase' }}>Semester(s)</th>
                          <th style={{ padding: '8px 10px', fontSize: '11px', fontWeight: 700, color: 'var(--muted)', textTransform: 'uppercase', whiteSpace: 'nowrap' }}>Upload Date</th>
                          <th style={{ padding: '8px 10px', fontSize: '11px', fontWeight: 700, color: 'var(--muted)', textTransform: 'uppercase', textAlign: 'right', whiteSpace: 'nowrap' }}>Actions</th>
                        </tr>
                      </thead>
                      <tbody>
                        {displayedSheetStats.length === 0 ? (
                          <tr>
                            <td colSpan={7} style={{ padding: '18px', textAlign: 'center', color: 'var(--muted)' }}>
                              No uploaded sheets match your search/stream filter.
                            </td>
                          </tr>
                        ) : (
                          displayedSheetStats.map((sf) => {
                            const active = filterSourceFile === sf.name;
                            const checked = selectedSheetsForDelete.includes(sf.name);
                            const confirming = confirmDeleteSheet === sf.name;
                            return (
                              <tr
                                key={sf.name}
                                style={{
                                  borderBottom: '1px solid var(--line)',
                                  backgroundColor: active
                                    ? 'var(--accent-soft)'
                                    : checked
                                      ? 'rgba(220, 38, 38, 0.05)'
                                      : 'transparent'
                                }}
                              >
                                <td style={{ padding: '9px 10px', verticalAlign: 'top' }}>
                                  <button
                                    type="button"
                                    aria-label={`Select ${sf.name}`}
                                    onClick={() => {
                                      setConfirmInlineBulkDeleteSheets(false);
                                      setSelectedSheetsForDelete((prev) =>
                                        prev.includes(sf.name)
                                          ? prev.filter((x) => x !== sf.name)
                                          : [...prev, sf.name]
                                      );
                                    }}
                                    style={{ background: 'none', border: 'none', padding: 0, cursor: 'pointer', display: 'flex', color: checked ? '#dc2626' : 'var(--muted)', marginTop: '2px' }}
                                  >
                                    {checked ? <CheckSquare size={15} /> : <Square size={15} />}
                                  </button>
                                </td>
                                <td style={{ padding: '9px 8px', verticalAlign: 'top' }}>
                                  <span style={{
                                    display: 'inline-block',
                                    padding: '2px 6px',
                                    borderRadius: '6px',
                                    backgroundColor: 'var(--panel)',
                                    border: '1px solid var(--line)',
                                    fontSize: '10.5px',
                                    fontWeight: 700,
                                    color: 'var(--muted)'
                                  }}>
                                    #{sf.uploadOrder}
                                  </span>
                                </td>
                                <td style={{ padding: '9px 10px', verticalAlign: 'top', maxWidth: '330px' }}>
                                  <button
                                    type="button"
                                    onClick={() => { setFilterSourceFile(active ? 'ALL' : sf.name); setPage(1); }}
                                    style={{
                                      background: 'none',
                                      border: 'none',
                                      padding: 0,
                                      cursor: 'pointer',
                                      textAlign: 'left',
                                      color: active ? 'var(--accent-glow, var(--accent))' : 'var(--ink)',
                                      fontWeight: 700,
                                      fontSize: '12px',
                                      wordBreak: 'break-word'
                                    }}
                                    title="Click to filter students from this sheet"
                                  >
                                    {sf.name}
                                  </button>
                                  <div style={{ marginTop: '3px', fontSize: '11px', color: 'var(--muted)', display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
                                    <span><strong>{sf.studentCount.toLocaleString()}</strong> students</span>
                                    <span>&bull; <strong>{sf.count.toLocaleString()}</strong> rows</span>
                                    <span>&bull; <strong>{sf.termCount}</strong> terms</span>
                                    {active && (
                                      <span style={{ color: 'var(--accent)', fontWeight: 700 }}>• Viewing</span>
                                    )}
                                  </div>
                                </td>
                                <td style={{ padding: '9px 10px', verticalAlign: 'top' }}>
                                  <div style={{ display: 'flex', gap: '4px', flexWrap: 'wrap' }}>
                                    {sf.streams.length > 0 ? sf.streams.map((st) => {
                                      const c = getProgrammeTagStyle(st.tag, rulesConfig);
                                      return (
                                        <span
                                          key={st.tag}
                                          style={{
                                            display: 'inline-flex',
                                            alignItems: 'center',
                                            gap: '4px',
                                            padding: '2px 7px',
                                            borderRadius: '999px',
                                            fontSize: '10.5px',
                                            fontWeight: 700,
                                            backgroundColor: c.bg,
                                            border: `1px solid ${c.border}`,
                                            color: c.color,
                                            whiteSpace: 'nowrap'
                                          }}
                                          title={`${st.tag}: ${st.studentCount.toLocaleString()} students, ${st.rowCount.toLocaleString()} rows`}
                                        >
                                          {st.tag}
                                          <span style={{ fontWeight: 600, opacity: 0.85 }}>{st.studentCount.toLocaleString()}</span>
                                        </span>
                                      );
                                    }) : (
                                      <span style={{ color: 'var(--muted)', fontSize: '11px' }}>—</span>
                                    )}
                                  </div>
                                </td>
                                <td style={{ padding: '9px 10px', verticalAlign: 'top' }}>
                                  <div style={{ display: 'flex', gap: '4px', flexWrap: 'wrap', maxWidth: '220px' }}>
                                    {sf.semesters.length > 0 ? sf.semesters.map((sem) => (
                                      <span
                                        key={sem.badge}
                                        style={{
                                          display: 'inline-block',
                                          padding: '2px 7px',
                                          borderRadius: '6px',
                                          fontSize: '10.5px',
                                          fontWeight: 600,
                                          backgroundColor: 'var(--panel)',
                                          border: '1px solid var(--line)',
                                          color: 'var(--ink)',
                                          whiteSpace: 'nowrap'
                                        }}
                                        title={`${sem.badge}: ${sem.rowCount.toLocaleString()} rows`}
                                      >
                                        {sem.badge}
                                      </span>
                                    )) : (
                                      <span style={{ color: 'var(--muted)', fontSize: '11px' }}>—</span>
                                    )}
                                  </div>
                                </td>
                                <td style={{ padding: '9px 10px', verticalAlign: 'top', whiteSpace: 'nowrap' }}>
                                  <div style={{ fontSize: '11.5px', fontWeight: 700, color: 'var(--ink)' }}>
                                    {sf.uploadDateLabel}
                                  </div>
                                  {sf.uploadDateSource && (
                                    <div style={{ fontSize: '10px', color: 'var(--muted)', marginTop: '2px' }}>
                                      {sf.uploadDateSource}
                                    </div>
                                  )}
                                </td>
                                <td style={{ padding: '9px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                                  <div style={{ display: 'inline-flex', gap: '5px', alignItems: 'center' }}>
                                    <button
                                      type="button"
                                      onClick={() => { setFilterSourceFile(active ? 'ALL' : sf.name); setPage(1); }}
                                      style={{
                                        ...styles.btn,
                                        padding: '4px 8px',
                                        fontSize: '11px',
                                        borderColor: active ? 'var(--accent)' : 'var(--line)',
                                        backgroundColor: active ? 'var(--accent-soft)' : 'var(--panel)',
                                        color: active ? 'var(--accent-glow, var(--accent))' : 'var(--ink)'
                                      }}
                                    >
                                      {active ? 'Viewing ✓' : 'Filter'}
                                    </button>
                                    {confirming ? (
                                      <>
                                        <button
                                          type="button"
                                          onClick={() => applyBulkDeleteBySourceFiles([sf.name])}
                                          style={{ ...styles.dangerBtn, padding: '4px 8px', fontSize: '10.5px' }}
                                        >
                                          Remove
                                        </button>
                                        <button
                                          type="button"
                                          onClick={() => setConfirmDeleteSheet(null)}
                                          style={{ ...styles.btn, padding: '4px 6px', fontSize: '10.5px' }}
                                        >
                                          <X size={11} />
                                        </button>
                                      </>
                                    ) : (
                                      <button
                                        type="button"
                                        onClick={() => setConfirmDeleteSheet(sf.name)}
                                        title={`Delete all rows uploaded from "${sf.name}"`}
                                        style={{
                                          ...styles.btn,
                                          padding: '4px 7px',
                                          color: '#dc2626'
                                        }}
                                      >
                                        <Trash2 size={12} />
                                      </button>
                                    )}
                                  </div>
                                </td>
                              </tr>
                            );
                          })
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>
            )}
          </section>
        )}

        {/* Simplified, High-Signal Filter & Controls Toolbar */}
        {rawEntries.length > 0 && (
          <section style={{ ...styles.card, padding: '14px 16px', display: 'flex', flexDirection: 'column', gap: '11px' }}>
            {/* Row 1: One-Click Transfer & Stream Lens Pills */}
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
              <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap', alignItems: 'center' }}>
                {[
                  { key: 'ALL', label: `All (${allStudents.length.toLocaleString()})`, activeColor: 'var(--accent)' },
                  { key: 'college_transfer', label: `College Transfers (${transferStats.collegeTransfers.toLocaleString()})`, activeColor: '#d97706' },
                  { key: 'programme_change', label: `Programme Changes (${transferStats.programmeChanges.toLocaleString()})`, activecolor: 'var(--rose-ink)' },
                  { key: 'any_transfer', label: `Any Transfer (${transferStats.anyTransfer.toLocaleString()})`, activeColor: '#7c3aed' }
                ].map((tab) => {
                  const active = filterTransfer === tab.key;
                  return (
                    <button
                      key={tab.key}
                      type="button"
                      onClick={() => { setFilterTransfer(tab.key); setPage(1); }}
                      style={{
                        ...styles.btn,
                        padding: '5px 11px',
                        fontSize: '12px',
                        borderRadius: '999px',
                        backgroundColor: active ? tab.activeColor : 'var(--bg)',
                        color: active ? '#ffffff' : 'var(--ink)',
                        borderColor: active ? tab.activeColor : 'var(--line)'
                      }}
                    >
                      {tab.label}
                    </button>
                  );
                })}

                <span style={{ width: '1px', height: '18px', backgroundColor: 'var(--line)', margin: '0 4px' }} />

                {fyugpSummaryStats.restrictionAny > 0 && (
                  <>
                    <button
                      type="button"
                      onClick={() => {
                        setFilterEligibility(filterEligibility === 'restriction_flagged' ? 'ALL' : 'restriction_flagged');
                        setPage(1);
                      }}
                      style={{
                        ...styles.btn,
                        padding: '5px 11px',
                        fontSize: '12px',
                        borderRadius: '999px',
                        backgroundColor: filterEligibility === 'restriction_flagged' ? '#e11d48' : 'var(--rose-soft)',
                        color: filterEligibility === 'restriction_flagged' ? '#ffffff' : 'var(--rose-ink)',
                        borderColor: '#e11d48'
                      }}
                    >
                      <ShieldAlert size={12} /> Restriction Flagged ({fyugpSummaryStats.restrictionFlagged.toLocaleString()})
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setFilterEligibility(filterEligibility === 'restriction_permitted' ? 'ALL' : 'restriction_permitted');
                        setPage(1);
                      }}
                      style={{
                        ...styles.btn,
                        padding: '5px 11px',
                        fontSize: '12px',
                        borderRadius: '999px',
                        backgroundColor: filterEligibility === 'restriction_permitted' ? '#059669' : 'var(--success-soft)',
                        color: filterEligibility === 'restriction_permitted' ? '#ffffff' : 'var(--success-ink)',
                        borderColor: '#059669'
                      }}
                    >
                      <ShieldCheck size={12} /> Univ. Permitted ({fyugpSummaryStats.restrictionPermitted.toLocaleString()})
                    </button>
                    <span style={{ width: '1px', height: '18px', backgroundColor: 'var(--line)', margin: '0 4px' }} />
                  </>
                )}

                {enabledStreamIds.map((streamKey) => {
                  const active = filterProgrammeTag === streamKey;
                  const sSty = getProgrammeTagStyle(streamKey, rulesConfig);
                  return (
                    <button
                      key={streamKey}
                      type="button"
                      onClick={() => { setFilterProgrammeTag(active ? 'ALL' : streamKey); setPage(1); }}
                      style={{
                        ...styles.btn,
                        padding: '4px 10px',
                        fontSize: '11.5px',
                        borderRadius: '999px',
                        backgroundColor: active ? sSty.color : sSty.bg,
                        color: active ? '#ffffff' : sSty.color,
                        borderColor: active ? sSty.color : sSty.border
                      }}
                    >
                      {streamKey} ({(programmeTagCounts[streamKey] || 0).toLocaleString()})
                    </button>
                  );
                })}
              </div>

              <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                <button
                  type="button"
                  onClick={() => navigate('/master-definitions?tab=subject_codes')}
                  style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }}
                  title="Manage Subject Codes (BOT → Botany) and College Directory in Master Definitions"
                >
                  <BookOpen size={13} /> Subject Master
                </button>
                <button
                  type="button"
                  onClick={() => setViewMode('cards')}
                  style={{
                    ...styles.btn,
                    padding: '5px 10px',
                    fontSize: '11.5px',
                    backgroundColor: viewMode === 'cards' ? 'var(--accent-soft)' : 'var(--bg)',
                    borderColor: viewMode === 'cards' ? 'var(--accent)' : 'var(--line)',
                    color: viewMode === 'cards' ? 'var(--accent-glow, var(--accent))' : 'var(--ink)'
                  }}
                >
                  <LayoutGrid size={13} /> Cards
                </button>
                <button
                  type="button"
                  onClick={() => setViewMode('table')}
                  style={{
                    ...styles.btn,
                    padding: '5px 10px',
                    fontSize: '11.5px',
                    backgroundColor: viewMode === 'table' ? 'var(--accent-soft)' : 'var(--bg)',
                    borderColor: viewMode === 'table' ? 'var(--accent)' : 'var(--line)',
                    color: viewMode === 'table' ? 'var(--accent-glow, var(--accent))' : 'var(--ink)'
                  }}
                >
                  <TableIcon size={13} /> Table
                </button>
              </div>
            </div>

            {/* Row 2: Clean Primary Search + College / Major / Minor / FYUGP Filters */}
            <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
              <div style={{ position: 'relative', flex: '1 1 250px' }}>
                <Search size={14} style={{ position: 'absolute', left: '11px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => { setSearchQuery(e.target.value); setPage(1); }}
                  placeholder="Search PRN, Seat No (e.g. SS24BOTR910), College, Major, Course..."
                  style={{ ...styles.input, width: '100%', paddingLeft: '34px' }}
                />
                {searchQuery && (
                  <button
                    type="button"
                    onClick={() => { setSearchQuery(''); setPage(1); }}
                    style={{ position: 'absolute', right: '8px', top: '50%', transform: 'translateY(-50%)', background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer' }}
                  >
                    <X size={14} />
                  </button>
                )}
              </div>

              <select
                value={filterCollege}
                onChange={(e) => { setFilterCollege(e.target.value); setPage(1); }}
                style={{ ...styles.input, maxWidth: '250px' }}
                aria-label="Filter by College Code"
              >
                <option value="ALL">All Colleges ({collegeOptions.length})</option>
                {collegeOptions.map((c) => (
                  <option key={c.code} value={c.code}>
                    {c.label} ({c.count.toLocaleString()})
                  </option>
                ))}
              </select>

              <select
                value={filterMajorSubject}
                onChange={(e) => { setFilterMajorSubject(e.target.value); setPage(1); }}
                style={{ ...styles.input, maxWidth: '215px' }}
                aria-label="Filter by DSC Major Subject"
              >
                <option value="ALL">All Majors ({majorSubjectOptions.length})</option>
                {majorSubjectOptions.map((m) => (
                  <option key={m.code} value={m.code}>
                    Major: {m.label} ({m.count.toLocaleString()})
                  </option>
                ))}
              </select>

              <select
                value={filterMinorSubject}
                onChange={(e) => { setFilterMinorSubject(e.target.value); setPage(1); }}
                style={{ ...styles.input, maxWidth: '215px' }}
                aria-label="Filter by DSC Minor Subject"
              >
                <option value="ALL">All Minors ({minorSubjectOptions.length})</option>
                {minorSubjectOptions.map((m) => (
                  <option key={m.code} value={m.code}>
                    Minor: {m.label} ({m.count.toLocaleString()})
                  </option>
                ))}
              </select>

              <select
                value={filterEligibility}
                onChange={(e) => { setFilterEligibility(e.target.value); setPage(1); }}
                style={{ ...styles.input, maxWidth: '215px' }}
                aria-label="Filter by FYUGP Exit and 4th-Year Eligibility"
              >
                <option value="ALL">Pathway &amp; FYUGP Audit: All</option>
                <option value="single_major">Pathway: Single Major ({fyugpSummaryStats.singleMajor.toLocaleString()})</option>
                <option value="major_with_minor">Pathway: Major with Minor ({fyugpSummaryStats.majorWithMinor.toLocaleString()})</option>
                <option value="major_vocational_minor">Pathway: Major + Vocational Minor ({(fyugpSummaryStats.majorWithVocationalMinor || 0).toLocaleString()})</option>
                <option value="major_multi_disc">Pathway: Major + 2 Disciplines ({fyugpSummaryStats.majorMultiDisc.toLocaleString()})</option>
                <option value="double_major">Pathway: Double Major ({fyugpSummaryStats.doubleMajor.toLocaleString()})</option>
                <option value="multidisciplinary">Pathway: Multidisciplinary ({fyugpSummaryStats.multidisciplinary.toLocaleString()})</option>
                {(rulesConfig?.customPathways || []).filter((cp) => cp.enabled !== false).map((cp) => (
                  <option key={`custom_pw:${cp.id}`} value={`custom_pw:${cp.id}`}>
                    Pathway: {cp.label} ({(fyugpSummaryStats.customPathways?.[cp.id] || 0).toLocaleString()})
                  </option>
                ))}
                <option value="exit3_eligible">3-Yr Exit Eligible ({fyugpSummaryStats.exit3Eligible.toLocaleString()})</option>
                <option value="exit3_deficit">3-Yr Exit Deficit ({fyugpSummaryStats.exit3Deficit.toLocaleString()})</option>
                <option value="exit3_provisional">3-Yr Exit Provisional, Results Awaited ({fyugpSummaryStats.exit3Provisional.toLocaleString()})</option>
                <option value="honours_eligible">4-Yr Honours ({rulesConfig?.baseRules?.HONOURS_RULE_LABEL || 'Cl. 10.3.1'}) ({fyugpSummaryStats.honoursEligible.toLocaleString()})</option>
                <option value="research_eligible">Honours w/ Research ≥{rulesConfig?.baseRules?.RESEARCH_MIN_PERCENT ?? 75}% ({fyugpSummaryStats.researchEligible.toLocaleString()})</option>
                <option value="exit4_eligible">4-Yr Exit {rulesConfig?.baseRules?.EXIT_4YR_MIN_CREDITS ?? 177} cr ({fyugpSummaryStats.exit4Eligible.toLocaleString()})</option>
                <option value="foundation_deficit">Foundation Deficit &lt;{rulesConfig?.baseRules?.FOUNDATION_TOTAL_CREDITS ?? 39} cr ({fyugpSummaryStats.foundationDeficit.toLocaleString()})</option>
                <option value="missing_intern">Missing Internship {rulesConfig?.baseRules?.INTERNSHIP_CREDITS ?? 2} cr ({fyugpSummaryStats.missingIntern.toLocaleString()})</option>
                <option value="missing_kks">Missing Mandatory Courses ({fyugpSummaryStats.missingKks.toLocaleString()})</option>
                <option value="restriction_flagged">⚠ Restriction Flagged ({fyugpSummaryStats.restrictionFlagged.toLocaleString()})</option>
                <option value="blocks_exit_violation">⛔ Exit-Blocking Restrictions ({fyugpSummaryStats.blocksExitViolation.toLocaleString()})</option>
                <option value="restriction_permitted">✓ Univ. Permitted — PRN ({fyugpSummaryStats.restrictionPermitted.toLocaleString()})</option>
                <option value="restriction_any">All Paper Restrictions ({fyugpSummaryStats.restrictionAny.toLocaleString()})</option>
                <option value="absent_or_failed">Absent / Failed Courses ({fyugpSummaryStats.absentOrFailed.toLocaleString()})</option>
                <option value="results_pending">Papers Without a Complete Result ({fyugpSummaryStats.resultsPending.toLocaleString()})</option>
                <option value="over_credit_cap">Exceeds Credit Cap ({fyugpSummaryStats.overCreditCap.toLocaleString()})</option>
                <option value="underloaded_sem">Underloaded Semesters ({fyugpSummaryStats.underloadedSem.toLocaleString()})</option>
                <option value="overloaded_sem">Over Semester Credit Limit ({fyugpSummaryStats.overloadedSem.toLocaleString()})</option>
                <option value="paper_count_mismatch">Semester Paper Count Mismatch ({fyugpSummaryStats.paperCountMismatch.toLocaleString()})</option>
                <option value="paper_count_exception">Semester Paper Count Exceptions ({fyugpSummaryStats.paperCountException.toLocaleString()})</option>
                <option value="multi_minor_planner">Multi-Minor Credit Planner ({fyugpSummaryStats.multiMinorPlanner.toLocaleString()})</option>
                <option value="fast_track">Fast-Track N-1 ({fyugpSummaryStats.fastTrack.toLocaleString()})</option>
                <option value="slow_pace">Slow-Pace N+2 ({fyugpSummaryStats.slowPace.toLocaleString()})</option>
              </select>

                <button
                  type="button"
                  onClick={() => setShowAdvancedFilters((v) => !v)}
                  style={{
                    ...styles.btn,
                    padding: '8px 11px',
                    fontSize: '12px',
                    backgroundColor: showAdvancedFilters ? 'var(--accent-soft)' : 'var(--bg)',
                    borderColor: showAdvancedFilters ? 'var(--accent)' : 'var(--line)',
                    color: showAdvancedFilters ? 'var(--accent-glow, var(--accent))' : 'var(--ink)'
                  }}
                >
                  <SlidersHorizontal size={13} /> {showAdvancedFilters ? 'Hide Options' : 'More'}
                </button>
            </div>

            {/* Row 2b: Course Display Layout & Focus Bar + Active Result Counter */}
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px', paddingTop: '8px', borderTop: '1px solid var(--line)', fontSize: '12px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                <span style={{ fontWeight: 700, color: 'var(--muted)' }}>Group Courses:</span>
                <button
                  type="button"
                  onClick={() => setCourseLayout('category')}
                  style={{
                    ...styles.btn,
                    padding: '4px 10px',
                    fontSize: '11.5px',
                    borderRadius: '999px',
                    backgroundColor: courseLayout === 'category' ? '#0369a1' : 'var(--bg)',
                    color: courseLayout === 'category' ? '#ffffff' : 'var(--ink)',
                    borderColor: courseLayout === 'category' ? '#0369a1' : 'var(--line)'
                  }}
                >
                  By FYUGP Group (Major / Minor / Gen. Foundation)
                </button>
                <button
                  type="button"
                  onClick={() => setCourseLayout('semester')}
                  style={{
                    ...styles.btn,
                    padding: '4px 10px',
                    fontSize: '11.5px',
                    borderRadius: '999px',
                    backgroundColor: courseLayout === 'semester' ? '#0369a1' : 'var(--bg)',
                    color: courseLayout === 'semester' ? '#ffffff' : 'var(--ink)',
                    borderColor: courseLayout === 'semester' ? '#0369a1' : 'var(--line)'
                  }}
                >
                  By Semester
                </button>

                <span style={{ width: '1px', height: '16px', backgroundColor: 'var(--line)', margin: '0 4px' }} />

                <span style={{ fontWeight: 700, color: 'var(--muted)' }}>Focus:</span>
                {[
                  { key: 'ALL', label: 'All Courses', color: 'var(--accent)' },
                  { key: 'foundation', label: 'Gen. Foundation (AEC/MDC/VAC/SEC)', color: 'var(--info-ink)' },
                  { key: 'discipline', label: 'Major / Minor (DSC/DSE)', color: 'var(--indigo-ink)' },
                  { key: 'internship', label: 'Internship', color: 'var(--warning-ink)' }
                ].map((cf) => {
                  const active = courseFocus === cf.key;
                  return (
                    <button
                      key={cf.key}
                      type="button"
                      onClick={() => setCourseFocus(cf.key)}
                      style={{
                        ...styles.btn,
                        padding: '3px 9px',
                        fontSize: '11px',
                        borderRadius: '999px',
                        backgroundColor: active ? cf.color : 'var(--bg)',
                        color: active ? '#ffffff' : 'var(--ink)',
                        borderColor: active ? cf.color : 'var(--line)'
                      }}
                    >
                      {cf.label}
                    </button>
                  );
                })}
              </div>

              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                <span style={{ color: 'var(--muted)', fontWeight: 600 }}>
                  Showing <strong style={{ color: 'var(--ink)' }}>{filteredStudents.length.toLocaleString()}</strong> of {allStudents.length.toLocaleString()} students
                </span>
                {filteredStudents.length > 0 && activeFilterCount > 0 && (
                  <button
                    type="button"
                    disabled={Boolean(isExporting)}
                    onClick={() => handleDownloadFyugpReport('current_filtered', 'Filtered FYUGP Audit Report', 'FYUGP_Filtered_Audit')}
                    style={{
                      ...styles.btn,
                      padding: '3px 9px',
                      fontSize: '11.5px',
                      color: 'var(--info-ink)',
                      borderColor: 'var(--accent)',
                      backgroundColor: 'var(--info-soft)'
                    }}
                  >
                    <Download size={12} /> {isExporting === 'current_filtered' ? 'Exporting...' : 'Export Filtered Audit'}
                  </button>
                )}
                {activeFilterCount > 0 && (
                  <button
                    type="button"
                    onClick={clearAllFilters}
                    style={{
                      ...styles.btn,
                      padding: '3px 9px',
                      fontSize: '11.5px',
                      color: '#dc2626',
                      borderColor: 'rgba(220, 38, 38, 0.35)'
                    }}
                  >
                    <X size={12} /> Clear Filters ({activeFilterCount})
                  </button>
                )}
              </div>
            </div>

            {/* Row 3: Collapsible Advanced Filters & Bulk Controls */}
            {showAdvancedFilters && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '10px', paddingTop: '10px', borderTop: '1px dashed var(--line)' }}>
                <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
                  <select
                    value={filterFaculty}
                    onChange={(e) => { setFilterFaculty(e.target.value); setPage(1); }}
                    style={styles.input}
                  >
                    <option value="ALL">All Faculties ({facultyOptions.length})</option>
                    {facultyOptions.map((f) => <option key={f} value={f}>{f}</option>)}
                  </select>

                  <select
                    value={filterUserType}
                    onChange={(e) => { setFilterUserType(e.target.value); setPage(1); }}
                    style={styles.input}
                  >
                    <option value="ALL">All User Types</option>
                    {userTypeOptions.map((ut) => <option key={ut} value={ut}>{ut}</option>)}
                  </select>

                  <select
                    value={filterImportType}
                    onChange={(e) => { setFilterImportType(e.target.value); setPage(1); }}
                    style={styles.input}
                  >
                    <option value="ALL">All Import Types</option>
                    {importTypeOptions.map((it) => <option key={it} value={it}>{it}</option>)}
                  </select>

                  <select
                    value={sortBy}
                    onChange={(e) => { setSortBy(e.target.value); setPage(1); }}
                    style={styles.input}
                    aria-label="Sort students"
                  >
                    <option value="terms_desc">Sort: Multi-Term First</option>
                    <option value="credits_desc">Sort: Highest Credits First</option>
                    <option value="prn">Sort: PRN Ascending</option>
                    <option value="courses_desc">Sort: Most Courses First</option>
                  </select>

                  <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12px', fontWeight: 600, marginLeft: '4px', cursor: 'pointer' }}>
                    <input
                      type="checkbox"
                      checked={multiTermOnly}
                      onChange={(e) => { setMultiTermOnly(e.target.checked); setPage(1); }}
                    />
                    Multi-Term (2+)
                  </label>

                  <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12px', fontWeight: 600, cursor: 'pointer' }}>
                    <input
                      type="checkbox"
                      checked={multiSeatOnly}
                      onChange={(e) => { setMultiSeatOnly(e.target.checked); setPage(1); }}
                    />
                    2+ Seats
                  </label>
                </div>

                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px' }}>
                  <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
                    <span style={{ fontSize: '12px', fontWeight: 700, color: 'var(--muted)' }}>Group By:</span>
                    <button
                      type="button"
                      onClick={() => { setGroupMode('prn_only'); setSelectedKeys([]); setPage(1); }}
                      style={{
                        ...styles.btn,
                        padding: '5px 11px',
                        fontSize: '12px',
                        backgroundColor: groupMode === 'prn_only' ? 'var(--accent)' : 'var(--bg)',
                        color: groupMode === 'prn_only' ? '#ffffff' : 'var(--ink)',
                        borderColor: groupMode === 'prn_only' ? 'var(--accent)' : 'var(--line)'
                      }}
                    >
                      Unique PRN (Merges Transfers)
                    </button>
                    <button
                      type="button"
                      onClick={() => { setGroupMode('prn_seat'); setSelectedKeys([]); setPage(1); }}
                      style={{
                        ...styles.btn,
                        padding: '5px 11px',
                        fontSize: '12px',
                        backgroundColor: groupMode === 'prn_seat' ? 'var(--accent)' : 'var(--bg)',
                        color: groupMode === 'prn_seat' ? '#ffffff' : 'var(--ink)',
                        borderColor: groupMode === 'prn_seat' ? 'var(--accent)' : 'var(--line)'
                      }}
                    >
                      Split by PRN + Seat
                    </button>
                  </div>

                  <div style={{ display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap' }}>
                    <button type="button" style={{ ...styles.btn, padding: '5px 10px', fontSize: '12px' }} onClick={toggleSelectPage}>
                      {allPageSelected ? <CheckSquare size={13} color="var(--accent)" /> : <Square size={13} />}
                      {allPageSelected ? `Unselect Page (${pagedStudents.length})` : `Select Page (${pagedStudents.length})`}
                    </button>

                    {filteredStudents.length > 0 && selectedKeys.length < filteredStudents.length && (
                      <button
                        type="button"
                        style={{ ...styles.btn, padding: '5px 10px', fontSize: '12px' }}
                        onClick={() => setSelectedKeys(filteredStudents.map((s) => s.studentKey))}
                      >
                        Select All Filtered ({filteredStudents.length})
                      </button>
                    )}

                    {filteredStudents.length > 0 && (
                      confirmFilteredDelete ? (
                        <div style={{ display: 'inline-flex', gap: '5px', alignItems: 'center' }}>
                          <button type="button" style={{ ...styles.dangerBtn, padding: '5px 10px', fontSize: '11.5px' }} onClick={handleBulkDeleteFiltered}>
                            Confirm Delete {filteredStudents.length}
                          </button>
                          <button type="button" style={{ ...styles.btn, padding: '5px 9px', fontSize: '11.5px' }} onClick={() => setConfirmFilteredDelete(false)}>
                            Cancel
                          </button>
                        </div>
                      ) : (
                        <button
                          type="button"
                          style={{ ...styles.btn, padding: '5px 10px', fontSize: '12px', color: '#dc2626' }}
                          onClick={() => setConfirmFilteredDelete(true)}
                        >
                          <Trash2 size={12} /> Delete Filtered ({filteredStudents.length})
                        </button>
                      )
                    )}
                  </div>
                </div>
              </div>
            )}
          </section>
        )}

        {/* Active Bulk Selection Action Bar */}
        {selectedKeys.length > 0 && (
          <section style={{
            padding: '12px 16px',
            borderRadius: '12px',
            backgroundColor: 'var(--accent-soft)',
            border: '1px solid var(--accent)',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            flexWrap: 'wrap',
            gap: '10px'
          }}>
            <div style={{ fontSize: '13px', fontWeight: 700, color: 'var(--accent-glow, var(--accent))' }}>
              Selected <strong>{selectedStudentObjects.length}</strong> student(s) ({selectedSignatures.length.toLocaleString()} course entries)
            </div>
            <div style={{ display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap' }}>
              <button
                type="button"
                style={styles.primaryBtn}
                onClick={() => {
                  const selectedRaw = selectedStudentObjects.flatMap((st) => st.courses.flatMap((c) => c.entries));
                  handleExportWorkbook(selectedStudentObjects, selectedRaw, 'Selected_Students_Courses');
                }}
              >
                <Download size={13} /> Export Selected ({selectedStudentObjects.length})
              </button>

              {confirmBulkDelete ? (
                <div style={{ display: 'inline-flex', gap: '6px', alignItems: 'center' }}>
                  <button type="button" style={styles.dangerBtn} onClick={handleBulkDeleteSelectedStudents}>
                    <Trash2 size={13} /> Confirm Delete Locally
                  </button>
                  <button type="button" style={styles.btn} onClick={() => setConfirmBulkDelete(false)}>
                    Cancel
                  </button>
                </div>
              ) : (
                <button
                  type="button"
                  style={styles.dangerBtn}
                  onClick={() => setConfirmBulkDelete(true)}
                >
                  <Trash2 size={13} /> Bulk Delete Selected ({selectedStudentObjects.length})
                </button>
              )}

              <button
                type="button"
                style={styles.btn}
                onClick={() => { setSelectedKeys([]); setConfirmBulkDelete(false); }}
              >
                Clear Selection
              </button>
            </div>
          </section>
        )}

        {/* Main Display */}
        {loadingInitial ? (
          <div
            style={{
              ...styles.card,
              textAlign: 'center',
              padding: '44px 28px',
              color: 'var(--muted)'
            }}
            title={
              fetchProgress && fetchProgress.total > 0
                ? `${fetchProgress.done.toLocaleString()} / ~${fetchProgress.total.toLocaleString()} records`
                : 'Decrypting and loading local vault'
            }
          >
            <div
              style={{
                maxWidth: '420px',
                margin: '0 auto',
                display: 'flex',
                flexDirection: 'column',
                alignItems: 'center',
                gap: '16px'
              }}
            >
              <div style={{ position: 'relative', width: '92px', height: '92px' }}>
                <svg width="92" height="92" viewBox="0 0 92 92" aria-hidden="true">
                  <circle
                    cx="46"
                    cy="46"
                    r="38"
                    stroke="var(--line)"
                    strokeWidth="7"
                    fill="none"
                  />
                  {fetchProgressPct !== null ? (
                    <circle
                      key="ring-det"
                      cx="46"
                      cy="46"
                      r="38"
                      stroke="var(--accent)"
                      strokeWidth="7"
                      strokeLinecap="round"
                      fill="none"
                      strokeDasharray={vaultRingCircumference}
                      strokeDashoffset={vaultRingCircumference * (1 - fetchProgressPct / 100)}
                      transform="rotate(-90 46 46)"
                      style={{ transition: 'stroke-dashoffset 120ms linear' }}
                    />
                  ) : (
                    <circle
                      key="ring-indet"
                      cx="46"
                      cy="46"
                      r="38"
                      stroke="var(--accent)"
                      strokeWidth="7"
                      strokeLinecap="round"
                      fill="none"
                      strokeDasharray="68 171"
                      className="og-ring-indeterminate"
                    />
                  )}
                </svg>
                <div
                  style={{
                    position: 'absolute',
                    inset: 0,
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'center',
                    fontSize: '20px',
                    fontWeight: 800,
                    color: 'var(--ink)',
                    fontVariantNumeric: 'tabular-nums'
                  }}
                >
                  {fetchProgressPct !== null ? `${fetchProgressPct}%` : '…'}
                </div>
              </div>

              <div style={{ fontSize: '15px', fontWeight: 700, color: 'var(--ink)' }}>
                Loading Local Vault
              </div>

              <div style={{ width: '100%' }}>
                <div
                  role="progressbar"
                  aria-valuemin={0}
                  aria-valuemax={100}
                  aria-valuenow={fetchProgressPct ?? undefined}
                  aria-label="Loading local vault"
                  style={{
                    position: 'relative',
                    width: '100%',
                    height: '10px',
                    borderRadius: '999px',
                    backgroundColor: 'var(--surface-subtle)',
                    border: '1px solid var(--line)',
                    overflow: 'hidden'
                  }}
                >
                  {fetchProgressPct !== null ? (
                    <div
                      key="bar-det"
                      className="og-progress-shimmer"
                      style={{
                        height: '100%',
                        width: `${fetchProgressPct}%`,
                        borderRadius: '999px',
                        background: 'linear-gradient(90deg, var(--accent), var(--accent-glow))',
                        transition: 'width 120ms linear'
                      }}
                    />
                  ) : (
                    <div
                      key="bar-indet"
                      className="og-progress-indeterminate"
                      style={{
                        background: 'linear-gradient(90deg, var(--accent), var(--accent-glow))'
                      }}
                    />
                  )}
                </div>

                <div
                  style={{
                    marginTop: '10px',
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'space-between',
                    gap: '12px',
                    fontSize: '12.5px'
                  }}
                >
                  <span>
                    {fetchProgress?.stage ||
                      (fetchProgressPct !== null
                        ? fetchProgressPct >= 100
                          ? 'Finalizing local vault...'
                          : 'Loading encrypted local vault...'
                        : 'Checking local vault...')}
                  </span>
                  <span
                    style={{
                      color: 'var(--accent)',
                      fontWeight: 700,
                      fontVariantNumeric: 'tabular-nums',
                      whiteSpace: 'nowrap'
                    }}
                  >
                    {fetchProgressPct !== null ? `${fetchProgressPct}% complete` : 'Starting...'}
                  </span>
                </div>
              </div>
            </div>
          </div>
        ) : rawEntries.length === 0 ? (
          <div style={{ ...styles.card, textAlign: 'center', padding: '44px 24px', color: 'var(--muted)' }}>
            <GraduationCap size={34} style={{ opacity: 0.65, marginBottom: '8px' }} />
            <h3 style={{ margin: '0 0 6px 0', color: 'var(--ink)', fontSize: '16px' }}>
              No Student Course Data in Local Vault Yet
            </h3>
            <p style={{ margin: '0 auto 14px', maxWidth: '600px', fontSize: '13px', lineHeight: 1.55 }}>
              This module runs 100% locally (Supabase disconnected). Load a saved <code>.rsbackup.json.gz</code> snapshot file,
              drag &amp; drop Programme Term Excel/CSV/ZIP files, or use Bulk Paste / Quick Add.
              {idbBackupMeta?.count > 0 && ` (Last IndexedDB backup: ${idbBackupMeta.count.toLocaleString()} entries)`}
              {diskVaultAvailable && diskVaultMeta?.count > 0 && ` (Last Mac Disk Vault backup: ${diskVaultMeta.count.toLocaleString()} entries)`}
            </p>
            <div style={{ display: 'flex', justifyContent: 'center', gap: '10px', flexWrap: 'wrap' }}>
              <button
                type="button"
                style={styles.btn}
                onClick={() => backupFileInputRef.current?.click()}
              >
                <HardDrive size={14} /> Load Backup File (.json.gz)
              </button>
              <button
                type="button"
                style={styles.btn}
                onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.studentCourseSelections)}
              >
                <FileSpreadsheet size={14} /> Download 20-Column Source Template
              </button>
              <button
                type="button"
                style={styles.primaryBtn}
                onClick={() => setBulkAddOpen(true)}
              >
                <Plus size={14} /> Bulk Paste / Quick Add Rows
              </button>
            </div>
          </div>
        ) : filteredStudents.length === 0 ? (
          <div style={{ ...styles.card, textAlign: 'center', padding: '40px', color: 'var(--muted)' }}>
            No students matched your current search or filter criteria.
          </div>
        ) : viewMode === 'cards' ? (
          <section style={{ display: 'flex', flexDirection: 'column', gap: '14px' }}>
            {pagedStudents.map((st) => {
              const isExpanded = Boolean(expandedCards[st.studentKey]);
              const isSelected = selectedKeySet.has(st.studentKey);
              const audit = fyugpAuditMap.get(st.studentKey);
              return (
                <article
                  key={st.studentKey}
                  style={{
                    ...styles.card,
                    padding: 0,
                    overflow: 'hidden',
                    borderColor: isSelected ? 'var(--accent)' : 'var(--line)'
                  }}
                >
                  {/* Student Card Banner */}
                  <div style={{
                    padding: '14px 18px',
                    borderBottom: '1px solid var(--line)',
                    backgroundColor: isSelected ? 'var(--accent-soft)' : 'var(--surface-subtle, var(--bg))',
                    display: 'flex',
                    justifyContent: 'space-between',
                    alignItems: 'center',
                    flexWrap: 'wrap',
                    gap: '12px'
                  }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
                      <button
                        type="button"
                        onClick={() => toggleSelectStudent(st.studentKey)}
                        style={{ background: 'none', border: 'none', padding: '2px', cursor: 'pointer', display: 'flex', color: isSelected ? 'var(--accent)' : 'var(--muted)' }}
                        aria-label={`Select student ${st.prn}`}
                      >
                        {isSelected ? <CheckSquare size={18} /> : <Square size={18} />}
                      </button>

                      <div style={{
                        padding: '6px 12px',
                        borderRadius: '9px',
                        backgroundColor: 'var(--accent)',
                        color: '#ffffff',
                        fontWeight: 800,
                        fontSize: '13px',
                        letterSpacing: '0.02em'
                      }}>
                        PRN: {st.prn || 'N/A'}
                      </div>
                      {audit && (() => {
                        const tagSty = getProgrammeTagStyle(audit.programmeTag, rulesConfig);
                        return (
                          <span
                            title={
                              audit.programmeTags?.length > 1
                                ? `Programme Stream(s) detected from Program Term Name: ${audit.programmeTags.join(', ')}`
                                : `Programme Stream detected from Program Term Name: ${audit.programmeTag}`
                            }
                            style={{
                              padding: '5px 10px',
                              borderRadius: '999px',
                              backgroundColor: tagSty.bg,
                              border: `1px solid ${tagSty.border}`,
                              color: tagSty.color,
                              fontWeight: 800,
                              fontSize: '11.5px',
                              letterSpacing: '0.03em'
                            }}
                          >
                            {audit.programmeTag}
                          </span>
                        );
                      })()}
                      <div style={{
                        padding: '6px 12px',
                        borderRadius: '9px',
                        backgroundColor: 'var(--panel)',
                        border: '1px solid var(--line)',
                        color: 'var(--ink)',
                        fontWeight: 700,
                        fontSize: '12.5px'
                      }}>
                        {st.seatNumbers.length > 1 ? 'Seats' : 'Seat'}: {st.seatNumbers.join(' → ') || 'N/A'}
                      </div>
                      {audit?.transferInfo?.currentCollegeLabel && (
                        <span
                          title={`College decoded from Seat Number (${audit.transferInfo.currentSeat?.raw || ''}) via College Email Directory`}
                          style={{
                            display: 'inline-flex',
                            alignItems: 'center',
                            gap: '5px',
                            padding: '5px 10px',
                            borderRadius: '999px',
                            backgroundColor: 'rgba(15, 118, 110, 0.11)',
                            border: '1px solid rgba(15, 118, 110, 0.28)',
                            color: 'var(--teal-ink)',
                            fontSize: '11.5px',
                            fontWeight: 700
                          }}
                        >
                          <Building2 size={12} /> {audit.transferInfo.currentCollegeLabel}
                        </span>
                      )}
                      {audit?.transferInfo?.hasCollegeTransfer && (
                        <span style={{
                          padding: '4px 10px',
                          borderRadius: '999px',
                          backgroundColor: 'rgba(245, 158, 11, 0.16)',
                          border: '1px solid rgba(245, 158, 11, 0.38)',
                          color: 'var(--warning-ink)',
                          fontSize: '11.5px',
                          fontWeight: 800
                        }}>
                          College Transfer
                        </span>
                      )}
                      {audit?.transferInfo?.hasProgrammeChange && (
                        <span style={{
                          padding: '4px 10px',
                          borderRadius: '999px',
                          backgroundColor: 'rgba(225, 29, 72, 0.14)',
                          border: '1px solid rgba(225, 29, 72, 0.34)',
                          color: 'var(--rose-ink)',
                          fontSize: '11.5px',
                          fontWeight: 800
                        }}>
                          Programme Change
                        </span>
                      )}
                      {st.seatNumbers.length > 1 && !audit?.transferInfo?.hasAnyTransfer && (
                        <span style={{
                          padding: '4px 10px',
                          borderRadius: '999px',
                          backgroundColor: 'rgba(245, 158, 11, 0.14)',
                          color: 'var(--warning-ink)',
                          fontSize: '11.5px',
                          fontWeight: 700
                        }}>
                          Seat Changed ({st.seatNumbers.length})
                        </span>
                      )}
                      {st.faculties.length > 0 && (
                        <span style={{
                          padding: '4px 10px',
                          borderRadius: '999px',
                          backgroundColor: 'rgba(2, 132, 199, 0.12)',
                          color: '#0284c7',
                          fontSize: '11.5px',
                          fontWeight: 700
                        }}>
                          Faculty: {st.faculties.join(', ')}
                        </span>
                      )}
                    </div>

                    <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                      <span style={{
                        padding: '4px 10px',
                        borderRadius: '999px',
                        backgroundColor: 'rgba(99, 102, 241, 0.12)',
                        color: '#6366f1',
                        fontSize: '11.5px',
                        fontWeight: 700
                      }}>
                        {st.totalTerms} {st.totalTerms === 1 ? 'Term' : 'Terms'}
                      </span>
                      <span style={{
                        padding: '4px 10px',
                        borderRadius: '999px',
                        backgroundColor: 'rgba(16, 185, 129, 0.12)',
                        color: '#059669',
                        fontSize: '11.5px',
                        fontWeight: 700
                      }}>
                        {st.totalCourses} {st.totalCourses === 1 ? 'Course' : 'Courses'}
                      </span>
                      <button
                        type="button"
                        style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }}
                        onClick={() => toggleExpandCard(st.studentKey)}
                      >
                        {isExpanded ? <ChevronUp size={13} /> : <ChevronDown size={13} />}
                        {isExpanded ? 'Compact' : `Expand (${st.totalEntries})`}
                      </button>
                      <button
                        type="button"
                        style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }}
                        onClick={() => setSelectedStudentKey(st.studentKey)}
                      >
                        <Eye size={13} /> Full Modal
                      </button>
                    </div>
                  </div>

                  {/* Highlighted College Transfer / Programme Change Strip */}
                  {audit?.transferInfo?.hasAnyTransfer && (
                    <div style={{
                      padding: '8px 18px',
                      borderBottom: '1px solid rgba(245, 158, 11, 0.28)',
                      backgroundColor: 'rgba(245, 158, 11, 0.08)',
                      display: 'flex',
                      flexWrap: 'wrap',
                      alignItems: 'center',
                      gap: '12px',
                      fontSize: '12px'
                    }}>
                      {audit.transferInfo.hasCollegeTransfer && (
                        <span style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', color: 'var(--warning-ink)', fontWeight: 700 }}>
                          <Building2 size={14} color="#d97706" />
                          <span>College Transfer:</span>
                          <span style={{ color: 'var(--ink)' }}>{audit.transferInfo.collegeTransferPath}</span>
                        </span>
                      )}
                      {audit.transferInfo.hasProgrammeChange && (
                        <span style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', color: '#9f1239', fontWeight: 700 }}>
                          <ArrowRightLeft size={14} color="#be123c" />
                          <span>Programme Change:</span>
                          <span style={{ color: 'var(--ink)' }}>{audit.transferInfo.programmeChangePath}</span>
                        </span>
                      )}
                    </div>
                  )}

                  {/* Programme-Course Restriction Flag / University Permission Strip */}
                  {audit?.courseRestrictions?.hasAnyFlag && (
                    <div style={{
                      padding: '9px 18px',
                      borderBottom: `1px solid ${audit.courseRestrictions.hasUnpermittedViolation ? 'rgba(225, 29, 72, 0.32)' : 'rgba(5, 150, 105, 0.32)'}`,
                      backgroundColor: audit.courseRestrictions.hasUnpermittedViolation ? 'rgba(225, 29, 72, 0.08)' : 'rgba(5, 150, 105, 0.08)',
                      display: 'flex',
                      flexWrap: 'wrap',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      gap: '10px',
                      fontSize: '12px'
                    }}>
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '3px', flex: 1, minWidth: '240px' }}>
                        {audit.courseRestrictions.flags.map((flag) => (
                          <div
                            key={flag.ruleId}
                            style={{
                              display: 'inline-flex',
                              alignItems: 'center',
                              flexWrap: 'wrap',
                              gap: '6px',
                              color: flag.hasUniversityPermission ? '#065f46' : '#9f1239',
                              fontWeight: 700
                            }}
                          >
                            {flag.hasUniversityPermission
                              ? <ShieldCheck size={14} color="#059669" />
                              : <ShieldAlert size={14} color="#be123c" />}
                            <span>
                              {flag.hasUniversityPermission
                                ? 'University Permission Flagged (PRN):'
                                : 'Restriction Flagged:'}
                            </span>
                            <span style={{ color: 'var(--ink)' }}>{flag.ruleName}</span>
                            {Array.isArray(flag.conflictPairs) && flag.conflictPairs.length > 0 && (
                              <span style={{
                                padding: '1px 6px',
                                borderRadius: '999px',
                                backgroundColor: 'var(--panel)',
                                border: '1px solid var(--line)',
                                fontSize: '10.5px',
                                fontWeight: 700,
                                color: flag.hasUniversityPermission ? '#047857' : '#be123c'
                              }}>
                                {flag.conflictPairs.join(', ')}
                              </span>
                            )}
                            <span style={{
                              padding: '1px 7px',
                              borderRadius: '999px',
                              backgroundColor: flag.hasUniversityPermission ? 'rgba(5, 150, 105, 0.14)' : 'rgba(225, 29, 72, 0.14)',
                              fontFamily: 'monospace',
                              fontSize: '11px',
                              fontWeight: 800
                            }}>
                              {flag.flaggedCourses.map((c) => c.courseCode).join(', ')}
                            </span>
                            {flag.hasUniversityPermission && flag.permission?.orderRef && (
                              <span style={{ color: 'var(--success-ink)', fontWeight: 700 }}>
                                · Ref: {flag.permission.orderRef}
                              </span>
                            )}
                            {flag.hasUniversityPermission && flag.permission?.note && (
                              <span style={{ color: 'var(--muted)', fontWeight: 600 }}>
                                ({flag.permission.note})
                              </span>
                            )}
                          </div>
                        ))}
                      </div>
                      <button
                        type="button"
                        style={{
                          ...styles.btn,
                          padding: '4px 10px',
                          fontSize: '11.5px',
                          borderColor: audit.courseRestrictions.hasUnpermittedViolation ? '#e11d48' : '#059669',
                          color: audit.courseRestrictions.hasUnpermittedViolation ? 'var(--rose-ink)' : 'var(--success-ink)'
                        }}
                        onClick={() => {
                          const primaryFlag =
                            audit.courseRestrictions.flags.find((f) => !f.hasUniversityPermission) ||
                            audit.courseRestrictions.flags[0];
                          openPermissionModalForStudent(st.prn, primaryFlag?.ruleId, primaryFlag?.permission || null);
                        }}
                      >
                        <ShieldCheck size={12} />
                        {audit.courseRestrictions.hasUnpermittedViolation ? 'Mark University Permitted' : 'Edit / Revoke'}
                      </button>
                    </div>
                  )}

                  {audit?.semesterPaperStatus?.hasViolation && (
                    <div style={{
                      padding: '7px 18px',
                      borderBottom: '1px solid rgba(217, 119, 6, 0.32)',
                      backgroundColor: 'rgba(217, 119, 6, 0.08)',
                      color: 'var(--warning-ink)',
                      fontSize: '12px',
                      display: 'flex',
                      justifyContent: 'space-between',
                      alignItems: 'center',
                      flexWrap: 'wrap',
                      gap: '10px'
                    }}>
                      <span><strong>Semester paper count:</strong> {audit.semesterPaperStatus.summaryText}</span>
                      <button
                        type="button"
                        style={{ ...styles.btn, padding: '4px 10px', fontSize: '11.5px' }}
                        onClick={() => {
                          const sems = new Set(audit.semesterPaperStatus.violations.map((v) => v.semester));
                          openPermissionModalForStudent(st.prn, semesterPaperPermissionId(sems.size === 1 ? [...sems][0] : 0));
                        }}
                      >
                        <ShieldCheck size={12} /> Allow exception
                      </button>
                    </div>
                  )}
                  {audit?.overloadedSemesters.length > 0 && (
                    <div style={{
                      padding: '7px 18px',
                      borderBottom: '1px solid rgba(217, 119, 6, 0.32)',
                      backgroundColor: 'rgba(217, 119, 6, 0.08)',
                      color: 'var(--warning-ink)',
                      fontSize: '12px'
                    }}>
                      <strong>Over {audit.overloadedSemesters[0].maxAllowed} credits in a semester:</strong>{' '}
                      {audit.overloadedSemesters.map((u) => `Sem ${u.semester} (${u.credits} cr)`).join(', ')}
                    </div>
                  )}
                  {(audit?.semesterPaperStatus?.hasException || audit?.creditWaiverText) && (
                    <div style={{
                      padding: '7px 18px',
                      borderBottom: '1px solid rgba(5, 150, 105, 0.32)',
                      backgroundColor: 'rgba(5, 150, 105, 0.08)',
                      color: 'var(--success-ink)',
                      fontSize: '12px'
                    }}>
                      <strong>Paper count exception:</strong> {[audit.semesterPaperStatus.exceptionText, audit.creditWaiverText].filter(Boolean).join('; ')}
                    </div>
                  )}

                  {/* Compact FYUGP Credit, Major/Minor & Eligibility Strip */}
                  {audit && (
                    <div style={{
                      padding: '10px 18px',
                      borderBottom: '1px solid var(--line)',
                      backgroundColor: 'var(--bg)',
                      display: 'flex',
                      flexDirection: 'column',
                      gap: '7px',
                      fontSize: '11.5px'
                    }}>
                      {/* Highlighted DSC/DSE Major & Minor Row */}
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                          {audit.detectedMajor && audit.detectedMajor.subjectCode !== '-' ? (
                            <span
                              title="Major identified from DSC/DSE course codes (e.g. KU1DSCBOT101 → BOT = Botany)"
                              style={{
                                padding: '4px 11px',
                                borderRadius: '999px',
                                backgroundColor: 'rgba(79, 70, 229, 0.14)',
                                border: '1px solid rgba(79, 70, 229, 0.32)',
                                color: 'var(--indigo-ink)',
                                fontWeight: 800,
                                fontSize: '12px'
                              }}
                            >
                              {audit.isDoubleMajor ? 'Major A' : 'Major'}: {audit.detectedMajor.subjectLabel} ({audit.majorACredits} cr · {audit.detectedMajor.coursesCount} DSC/DSE)
                            </span>
                          ) : (
                            <span style={{ color: 'var(--muted)', fontWeight: 600 }}>Major: Not Detected</span>
                          )}

                          {audit.isDoubleMajor && audit.majorB && audit.majorB.subjectCode !== '-' ? (
                            <span
                              title="Second Major (Double Major pathway) identified from DSC/DSE course codes"
                              style={{
                                padding: '4px 11px',
                                borderRadius: '999px',
                                backgroundColor: 'rgba(217, 119, 6, 0.14)',
                                border: '1px solid rgba(217, 119, 6, 0.34)',
                                color: 'var(--warning-ink)',
                                fontWeight: 800,
                                fontSize: '12px'
                              }}
                            >
                              Major B: {audit.majorB.subjectLabel} ({audit.majorBCredits} cr · {audit.majorB.coursesCount} DSC/DSE)
                            </span>
                          ) : audit.detectedMinors && audit.detectedMinors.length > 0 ? (
                            audit.detectedMinors.map((min) => (
                              <span
                                key={min.subjectCode}
                                title="Minor discipline identified from secondary DSC/DSE course codes per FYUGP regulation"
                                style={{
                                  padding: '4px 11px',
                                  borderRadius: '999px',
                                  backgroundColor: 'rgba(13, 148, 136, 0.13)',
                                  border: '1px solid rgba(13, 148, 136, 0.32)',
                                  color: 'var(--teal-ink)',
                                  fontWeight: 800,
                                  fontSize: '12px'
                                }}
                              >
                                {min.role}: {min.subjectLabel} ({min.credits} cr · {min.coursesCount} DSC/DSE)
                              </span>
                            ))
                          ) : (
                            <span style={{
                              padding: '3px 9px',
                              borderRadius: '999px',
                              backgroundColor: 'var(--surface-subtle)',
                              color: 'var(--muted)',
                              fontWeight: 600,
                              fontSize: '11.5px'
                            }}>
                              Minor: None Detected
                            </span>
                          )}
                        </div>

                        <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                          <span style={{
                            padding: '3px 9px',
                            borderRadius: '999px',
                            fontWeight: 700,
                            backgroundColor: audit.exit3Yr.eligible ? 'rgba(16, 185, 129, 0.14)' : 'rgba(100, 116, 139, 0.12)',
                            color: audit.exit3Yr.eligible ? '#059669' : 'var(--muted)'
                          }}>
                            3-Yr Exit: {audit.exit3Yr.eligible ? 'Eligible' : audit.exit3Yr.provisional ? 'Provisional, results awaited' : `${audit.exit3Yr.creditsRemaining} cr left`}
                          </span>
                          {audit.honoursEntry.eligible && (
                            <span style={{
                              padding: '3px 9px',
                              borderRadius: '999px',
                              fontWeight: 700,
                              backgroundColor: 'rgba(2, 132, 199, 0.14)',
                              color: '#0284c7'
                            }}>
                              4-Yr Honours ✓
                            </span>
                          )}
                          {audit.honoursResearchEntry.eligible && (
                            <span style={{
                              padding: '3px 9px',
                              borderRadius: '999px',
                              fontWeight: 700,
                              backgroundColor: 'rgba(124, 58, 237, 0.14)',
                              color: '#7c3aed'
                            }}>
                              Honours w/ Research ✓
                            </span>
                          )}
                          {audit.isDoubleMajor && (
                            <span
                              title={audit.honoursEntry.clause14_4Note}
                              style={{
                                padding: '3px 9px',
                                borderRadius: '999px',
                                fontWeight: 700,
                                backgroundColor: 'rgba(217, 119, 6, 0.14)',
                                color: 'var(--warning-ink)'
                              }}
                            >
                              Double Major (Cl. 14.4)
                            </span>
                          )}
                        </div>
                      </div>

                      {/* Credit Breakdown Row */}
                      <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                        <span style={{
                          padding: '2px 8px',
                          borderRadius: '999px',
                          backgroundColor: audit.exit3Yr.eligible ? 'rgba(16, 185, 129, 0.14)' : 'rgba(99, 102, 241, 0.12)',
                          color: audit.exit3Yr.eligible ? '#059669' : '#4f46e5',
                          fontWeight: 800
                        }}>
                          {audit.totalCredits} / {(audit.appliedRules || rulesConfig.baseRules).EXIT_3YR_MIN_CREDITS} cr
                        </span>
                        <span style={{ color: 'var(--muted)', fontWeight: 600 }}>
                          Pathway: <strong style={{ color: 'var(--ink)' }}>{audit.detectedPathway}</strong>
                        </span>
                        <span style={{ color: 'var(--muted)' }}>
                          Foundation: <strong>{audit.foundationTotal}/{(audit.appliedRules || rulesConfig.baseRules).FOUNDATION_TOTAL_CREDITS}</strong>
                          {(audit.foundationCategories || []).length > 0 && (
                            <> ({(audit.foundationCategories || []).map((fc) => `${fc.code} ${audit.foundationCredits?.[fc.code] ?? 0}/${fc.minCredits}`).join(' · ')})</>
                          )}
                        </span>
                        <span style={{ color: 'var(--muted)' }}>
                          Discipline: <strong>{audit.totalDisciplineCredits}/{(audit.appliedRules || rulesConfig.baseRules).DISCIPLINE_3YR_MIN_CREDITS}</strong>
                        </span>
                        {(audit.appliedRules || rulesConfig.baseRules).INTERNSHIP_REQUIRED !== false && (
                          <span style={{
                            padding: '2px 7px',
                            borderRadius: '6px',
                            backgroundColor: audit.internshipCredits >= (audit.appliedRules || rulesConfig.baseRules).INTERNSHIP_CREDITS ? 'rgba(16, 185, 129, 0.12)' : 'rgba(245, 158, 11, 0.12)',
                            color: audit.internshipCredits >= (audit.appliedRules || rulesConfig.baseRules).INTERNSHIP_CREDITS ? '#059669' : '#b45309',
                            fontWeight: 700
                          }}>
                            Intern {audit.internshipCredits >= (audit.appliedRules || rulesConfig.baseRules).INTERNSHIP_CREDITS
                              ? `✓ ${audit.internshipCredits} cr`
                              : `✗ ${audit.internshipCredits}/${(audit.appliedRules || rulesConfig.baseRules).INTERNSHIP_CREDITS}`}
                          </span>
                        )}
                        {(audit.mandatoryStatus || []).filter((ms) => ms.required && (ms.appliesToExit === 'exit3Yr' || ms.appliesToExit === 'both')).length > 0 && (
                          <span style={{
                            padding: '2px 7px',
                            borderRadius: '6px',
                            backgroundColor: audit.allMandatory3YrMet ? 'rgba(16, 185, 129, 0.12)' : 'rgba(245, 158, 11, 0.12)',
                            color: audit.allMandatory3YrMet ? '#059669' : '#b45309',
                            fontWeight: 700
                          }}>
                            {(audit.mandatoryStatus || []).length === 1 && audit.mandatoryStatus[0].id === 'kks_mdc'
                              ? `KKS ${audit.mandatoryStatus[0].met ? '✓' : '✗'}`
                              : `Mandatory ${audit.allMandatory3YrMet ? '✓' : `${audit.missingMandatoryRules?.length || 1} Short`}`}
                          </span>
                        )}
                        {audit.cumulativePercent !== null && (
                          <span style={{
                            padding: '2px 7px',
                            borderRadius: '6px',
                            backgroundColor: audit.honoursResearchEntry.clause3_10Met ? 'rgba(16, 185, 129, 0.12)' : 'var(--surface-subtle)',
                            color: audit.honoursResearchEntry.clause3_10Met ? '#059669' : 'var(--ink)',
                            fontWeight: 700
                          }}>
                            Sem 1–6: {formatScore(audit)}
                          </span>
                        )}
                      </div>

                      {/* Next-Sem Subject-Wise Credit Plan Line */}
                      {!audit.exit3Yr.eligible && audit.exitPlanner?.recommendedActionLine && (
                        <div style={{
                          padding: '5px 9px',
                          borderRadius: '7px',
                          backgroundColor: 'rgba(2, 132, 199, 0.08)',
                          border: '1px solid rgba(2, 132, 199, 0.22)',
                          color: 'var(--info-ink)',
                          fontSize: '11.5px',
                          fontWeight: 600
                        }}>
                          <strong>Next-Sem Plan:</strong> {audit.exitPlanner.recommendedActionLine}
                        </div>
                      )}
                    </div>
                  )}

                  {/* Courses Display: By FYUGP Category (Default) OR By Semester */}
                  <div style={{ padding: '12px 18px 16px', display: 'flex', flexDirection: 'column', gap: '10px' }}>
                    {(() => {
                      const matchesFocus = (cInfo) => {
                        if (courseFocus === 'ALL') return true;
                        if (courseFocus === 'foundation') return cInfo.isFoundation;
                        if (courseFocus === 'discipline') return cInfo.isDiscipline;
                        if (courseFocus === 'internship') return cInfo.isInternship;
                        return true;
                      };

                      const renderCourseTile = (course, semesterBadge = '') => {
                        const cInfo = classifyFyugpCourse(course, subjectCodeMap, rulesConfig);
                        if (!matchesFocus(cInfo)) return null;
                        const discRole = cInfo.isDiscipline ? (audit?.disciplineRoleByCode?.[cInfo.subjectCode] || '') : '';
                        const catStyle = getCourseCategoryStyle(cInfo, discRole);
                        const normCourseCode = normalizeFyugpCourseCode(course.courseCode);
                        const isRestrictedCourse = Boolean(
                          normCourseCode && audit?.courseRestrictions?.flaggedCourseCodeSet?.has(normCourseCode)
                        );
                        const isCoursePermitted = isRestrictedCourse && !audit?.courseRestrictions?.flags?.some(
                          (f) => !f.hasUniversityPermission && f.flaggedCourses.some((fc) => fc.normalizedCode === normCourseCode)
                        );
                        return (
                          <div
                            key={`${course.courseKey}_${semesterBadge}`}
                            style={{
                              backgroundColor: isRestrictedCourse
                                ? (isCoursePermitted ? 'rgba(5, 150, 105, 0.05)' : 'rgba(225, 29, 72, 0.05)')
                                : 'var(--panel)',
                              border: `1px solid ${isRestrictedCourse ? (isCoursePermitted ? '#059669' : '#be123c') : catStyle.border}`,
                              borderLeft: `3.5px solid ${isRestrictedCourse ? (isCoursePermitted ? '#059669' : '#be123c') : catStyle.color}`,
                              borderRadius: '8px',
                              padding: '8px 11px',
                              display: 'flex',
                              flexDirection: 'column',
                              gap: '4px'
                            }}
                          >
                            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                                <span style={{ fontFamily: 'monospace', fontSize: '12px', fontWeight: 800, color: 'var(--ink)' }}>
                                  {course.courseCode || 'NO CODE'}
                                </span>
                                <span style={{
                                  padding: '1px 7px',
                                  borderRadius: '999px',
                                  backgroundColor: catStyle.bg,
                                  color: catStyle.color,
                                  fontSize: '10px',
                                  fontWeight: 800
                                }}>
                                  {catStyle.tag}
                                </span>
                                {isRestrictedCourse && (
                                  <span style={{
                                    padding: '1px 7px',
                                    borderRadius: '999px',
                                    backgroundColor: isCoursePermitted ? 'rgba(5, 150, 105, 0.16)' : 'rgba(225, 29, 72, 0.16)',
                                    color: isCoursePermitted ? '#047857' : '#be123c',
                                    fontSize: '10px',
                                    fontWeight: 800
                                  }}>
                                    {isCoursePermitted ? 'Univ. Permitted' : 'Restricted Paper'}
                                  </span>
                                )}
                                {semesterBadge && (
                                  <span style={{
                                    padding: '1px 6px',
                                    borderRadius: '999px',
                                    backgroundColor: 'var(--surface-subtle)',
                                    color: 'var(--muted)',
                                    fontSize: '10px',
                                    fontWeight: 700
                                  }}>
                                    {semesterBadge}
                                  </span>
                                )}
                              </div>
                              {isNotPassed(audit, course) && (
                                <span
                                  title={lookupCourseResult(audit, course).reason}
                                  style={{ padding: '1px 7px', borderRadius: '6px', backgroundColor: 'rgba(225, 29, 72, 0.12)', color: RESULT_COLORS.failed, fontSize: '10px', fontWeight: 800 }}
                                >
                                  {lookupCourseResult(audit, course).status === 'absent' ? 'Absent' : 'Not passed'}
                                </span>
                              )}
                              {course.latestMarks !== '' && (
                                <span style={{
                                  padding: '1px 7px',
                                  borderRadius: '6px',
                                  backgroundColor: 'rgba(16, 185, 129, 0.12)',
                                  color: '#059669',
                                  fontSize: '11px',
                                  fontWeight: 800
                                }}>
                                  {course.latestMarks}{(course.amMaxMarks || course.atMaxMarks) ? ` / ${course.amMaxMarks || course.atMaxMarks}` : ''}
                                </span>
                              )}
                            </div>

                            <div style={{ fontSize: '12px', fontWeight: 600, lineHeight: 1.35, color: 'var(--ink)' }}>
                              {course.courseName || 'Unnamed Course'}
                            </div>

                            {isExpanded && (
                              <div style={{
                                marginTop: '5px',
                                paddingTop: '5px',
                                borderTop: '1px dashed var(--line)',
                                fontSize: '10.5px',
                                color: 'var(--muted)',
                                display: 'flex',
                                flexDirection: 'column',
                                gap: '3px'
                              }}>
                                {course.entries.map((en, idx) => (
                                  <div key={`${en.entrySignature}_${idx}`} style={{ padding: '3px 6px', borderRadius: '5px', backgroundColor: 'var(--bg)' }}>
                                    <strong>{[en.assessmentType, en.assessmentMethod, en.teachingLearningMethod].filter(Boolean).join(' · ') || 'Entry'}</strong>
                                    {en.marks ? ` — ${en.marks}` : ''}
                                    {en.remark ? ` (${en.remark})` : ''}
                                    {en.bundleNumber ? ` · Bundle ${en.bundleNumber}` : ''}
                                  </div>
                                ))}
                              </div>
                            )}
                          </div>
                        );
                      };

                      if (courseLayout === 'category') {
                        const countedKeys = new Set();
                        const buckets = {
                          major: { title: 'Major Discipline Courses (DSC / DSE)', accent: '#4338ca', bg: 'rgba(79, 70, 229, 0.05)', border: 'rgba(79, 70, 229, 0.24)', items: [], credits: 0 },
                          minor: { title: 'Minor Discipline Courses (DSC / DSE)', accent: '#0f766e', bg: 'rgba(13, 148, 136, 0.05)', border: 'rgba(13, 148, 136, 0.24)', items: [], credits: 0 },
                          foundation: { title: 'General Foundation Courses (AEC · MDC · VAC · SEC)', accent: '#0369a1', bg: 'rgba(2, 132, 199, 0.05)', border: 'rgba(2, 132, 199, 0.24)', items: [], credits: 0 },
                          internship: { title: 'Internship (Mandatory 2 cr by Sem 5)', accent: '#b45309', bg: 'rgba(217, 119, 6, 0.06)', border: 'rgba(217, 119, 6, 0.26)', items: [], credits: 0 },
                          other: { title: 'Other Discipline Courses', accent: '#475569', bg: 'var(--bg)', border: 'var(--line)', items: [], credits: 0 }
                        };

                        for (let ti = 0; ti < st.termsBreakdown.length; ti++) {
                          const tb = st.termsBreakdown[ti];
                          for (let ci = 0; ci < tb.courses.length; ci++) {
                            const course = tb.courses[ci];
                            const cInfo = classifyFyugpCourse(course, subjectCodeMap, rulesConfig);
                            if (!matchesFocus(cInfo)) continue;
                            const discRole = cInfo.isDiscipline ? (audit?.disciplineRoleByCode?.[cInfo.subjectCode] || '') : '';
                            const catStyle = getCourseCategoryStyle(cInfo, discRole);
                            const bucket = buckets[catStyle.groupKey] || buckets.other;
                            bucket.items.push({ course, semesterBadge: tb.semesterBadge });
                            if (!isNotPassed(audit, course) && !countedKeys.has(courseResultKey(course))) bucket.credits += cInfo.credits;
                            countedKeys.add(courseResultKey(course));
                          }
                        }

                        const nonEmptyBuckets = Object.entries(buckets).filter(([, b]) => b.items.length > 0);
                        if (nonEmptyBuckets.length === 0) {
                          return (
                            <div style={{ fontSize: '12px', color: 'var(--muted)', padding: '6px 0' }}>
                              No courses in this student record match the selected Course Focus filter.
                            </div>
                          );
                        }

                        return nonEmptyBuckets.map(([key, bucket]) => (
                          <div
                            key={key}
                            style={{
                              border: `1px solid ${bucket.border}`,
                              borderRadius: '10px',
                              padding: '10px 12px',
                              backgroundColor: bucket.bg
                            }}
                          >
                            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '8px', flexWrap: 'wrap', gap: '6px' }}>
                              <span style={{ fontSize: '12px', fontWeight: 800, color: bucket.accent }}>
                                {bucket.title}
                              </span>
                              <span style={{
                                padding: '2px 8px',
                                borderRadius: '999px',
                                backgroundColor: 'var(--panel)',
                                border: `1px solid ${bucket.border}`,
                                color: bucket.accent,
                                fontSize: '11px',
                                fontWeight: 800
                              }}>
                                {bucket.items.length} {bucket.items.length === 1 ? 'Course' : 'Courses'} · {bucket.credits} cr
                              </span>
                            </div>
                            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(280px, 1fr))', gap: '8px' }}>
                              {bucket.items.map(({ course, semesterBadge }) => renderCourseTile(course, semesterBadge))}
                            </div>
                          </div>
                        ));
                      }

                      // Semester-wise layout
                      return st.termsBreakdown.map((term) => {
                        const visibleTiles = term.courses
                          .map((course) => renderCourseTile(course, ''))
                          .filter(Boolean);
                        if (visibleTiles.length === 0) return null;
                        return (
                          <div key={term.programTermName} style={{
                            border: '1px solid var(--line)',
                            borderRadius: '10px',
                            padding: '10px 12px',
                            backgroundColor: 'var(--bg)'
                          }}>
                            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px', marginBottom: '8px' }}>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '7px', flexWrap: 'wrap' }}>
                                <span style={{
                                  padding: '2px 8px',
                                  borderRadius: '999px',
                                  backgroundColor: 'var(--accent-soft)',
                                  color: 'var(--accent-glow, var(--accent))',
                                  fontSize: '11px',
                                  fontWeight: 800
                                }}>
                                  {term.semesterBadge}
                                </span>
                                {(() => {
                                  const tStream = detectProgrammeStream(term.programTermName, rulesConfig);
                                  if (tStream.tag === 'Other') return null;
                                  const tSty = getProgrammeTagStyle(tStream.tag, rulesConfig);
                                  return (
                                    <span style={{
                                      padding: '2px 7px',
                                      borderRadius: '999px',
                                      backgroundColor: tSty.bg,
                                      border: `1px solid ${tSty.border}`,
                                      color: tSty.color,
                                      fontSize: '10.5px',
                                      fontWeight: 800
                                    }}>
                                      {tStream.tag}
                                    </span>
                                  );
                                })()}
                                <span style={{ fontSize: '12px', fontWeight: 700, color: 'var(--ink)' }}>
                                  {term.programTermName}
                                </span>
                                {term.seatNumbers && term.seatNumbers.length > 0 && (
                                  <span style={{
                                    padding: '2px 7px',
                                    borderRadius: '999px',
                                    backgroundColor: 'var(--surface-subtle)',
                                    border: '1px solid var(--line)',
                                    color: 'var(--muted)',
                                    fontSize: '10.5px',
                                    fontWeight: 700
                                  }}>
                                    Seat: {term.seatNumbers.join(', ')}
                                  </span>
                                )}
                              </div>
                              <span style={{ fontSize: '11px', color: 'var(--muted)', fontWeight: 600 }}>
                                {visibleTiles.length} {visibleTiles.length === 1 ? 'Course' : 'Courses'}
                              </span>
                            </div>
                            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(280px, 1fr))', gap: '8px' }}>
                              {visibleTiles}
                            </div>
                          </div>
                        );
                      });
                    })()}
                  </div>
                </article>
              );
            })}
          </section>
        ) : (
          /* Table View with Bulk Selection Checkboxes */
          <section style={{ ...styles.card, padding: 0, overflowX: 'auto' }}>
            <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '12.5px' }}>
              <thead>
                <tr style={{ backgroundColor: 'var(--surface-subtle, var(--bg))' }}>
                  <th style={{ padding: '11px 12px', borderBottom: '1px solid var(--line)', width: '36px' }}>
                    <button
                      type="button"
                      onClick={toggleSelectPage}
                      style={{ background: 'none', border: 'none', padding: 0, cursor: 'pointer', display: 'flex', color: allPageSelected ? 'var(--accent)' : 'var(--muted)' }}
                      aria-label="Select all students on current page"
                    >
                      {allPageSelected ? <CheckSquare size={16} /> : <Square size={16} />}
                    </button>
                  </th>
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>PRN</th>
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>Seat &amp; College</th>
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>Faculty</th>
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>Terms</th>
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>Courses</th>
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>FYUGP Major / Minor &amp; Exit</th>
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>Aggregated Selected Courses (All Terms)</th>
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)', textAlign: 'right' }}>Action</th>
                </tr>
              </thead>
              <tbody>
                {pagedStudents.map((st) => {
                  const isSelected = selectedKeySet.has(st.studentKey);
                  const audit = fyugpAuditMap.get(st.studentKey);
                  return (
                    <tr key={st.studentKey} style={{ backgroundColor: isSelected ? 'var(--accent-soft)' : 'transparent' }}>
                      <td style={{ padding: '11px 12px', borderBottom: '1px solid var(--line)' }}>
                        <button
                          type="button"
                          onClick={() => toggleSelectStudent(st.studentKey)}
                          style={{ background: 'none', border: 'none', padding: 0, cursor: 'pointer', display: 'flex', color: isSelected ? 'var(--accent)' : 'var(--muted)' }}
                          aria-label={`Select student ${st.prn}`}
                        >
                          {isSelected ? <CheckSquare size={16} /> : <Square size={16} />}
                        </button>
                      </td>
                      <td style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)', fontWeight: 700, fontFamily: 'monospace' }}>
                        <div>{st.prn || '-'}</div>
                        {audit && (() => {
                          const tagSty = getProgrammeTagStyle(audit.programmeTag, rulesConfig);
                          return (
                            <span style={{
                              display: 'inline-block',
                              marginTop: '4px',
                              padding: '1px 7px',
                              borderRadius: '999px',
                              fontFamily: 'var(--font-family, Inter, sans-serif)',
                              fontSize: '10px',
                              fontWeight: 800,
                              backgroundColor: tagSty.bg,
                              border: `1px solid ${tagSty.border}`,
                              color: tagSty.color
                            }}>
                              {audit.programmeTag}
                            </span>
                          );
                        })()}
                      </td>
                      <td style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)', minWidth: '210px' }}>
                        <div style={{ fontWeight: 700, fontFamily: 'monospace', fontSize: '12px' }}>
                          {st.seatNumbers.join(' → ') || '-'}
                        </div>
                        {audit?.transferInfo?.currentCollegeLabel && (
                          <div style={{ fontSize: '11px', color: 'var(--teal-ink)', fontWeight: 600, marginTop: '2px' }}>
                            {audit.transferInfo.currentCollegeLabel}
                          </div>
                        )}
                        {audit?.transferInfo?.hasCollegeTransfer && (
                          <div style={{ fontSize: '10.5px', color: 'var(--warning-ink)', fontWeight: 700, marginTop: '2px' }}>
                            College Transfer: {audit.transferInfo.collegeTransferPath}
                          </div>
                        )}
                        {audit?.transferInfo?.hasProgrammeChange && (
                          <div style={{ fontSize: '10.5px', color: 'var(--rose-ink)', fontWeight: 700, marginTop: '2px' }}>
                            Programme Change: {audit.transferInfo.programmeChangePath}
                          </div>
                        )}
                      </td>
                      <td style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)', color: 'var(--muted)' }}>
                        {st.faculties.join(', ') || '-'}
                      </td>
                      <td style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>
                        <span style={{
                          padding: '2px 8px',
                          borderRadius: '999px',
                          backgroundColor: 'rgba(99, 102, 241, 0.12)',
                          color: '#6366f1',
                          fontSize: '11px',
                          fontWeight: 700
                        }}>
                          {st.totalTerms}
                        </span>
                      </td>
                      <td style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>
                        <span style={{
                          padding: '2px 8px',
                          borderRadius: '999px',
                          backgroundColor: 'rgba(16, 185, 129, 0.12)',
                          color: '#059669',
                          fontSize: '11px',
                          fontWeight: 700
                        }}>
                          {st.totalCourses}
                        </span>
                      </td>
                      <td style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)', minWidth: '220px' }}>
                        {audit ? (
                          <div style={{ display: 'flex', flexDirection: 'column', gap: '4px', fontSize: '11px' }}>
                            {audit.detectedMajor && audit.detectedMajor.subjectCode !== '-' && (
                              <div style={{ fontWeight: 800, color: 'var(--indigo-ink)' }}>
                                {audit.isDoubleMajor ? 'Major A' : 'Major'}: {audit.detectedMajor.subjectLabel} ({audit.majorACredits} cr)
                              </div>
                            )}
                            {audit.isDoubleMajor && audit.majorB?.subjectCode !== '-' ? (
                              <div style={{ fontWeight: 700, color: 'var(--warning-ink)' }}>
                                Major B: {audit.majorB.subjectLabel} ({audit.majorBCredits} cr)
                              </div>
                            ) : audit.detectedMinors?.length > 0 ? (
                              <div style={{ fontWeight: 700, color: 'var(--teal-ink)' }}>
                                Minor: {audit.detectedMinors.map((m) => `${m.subjectLabel} (${m.credits} cr)`).join(', ')}
                              </div>
                            ) : null}
                            <div style={{ fontWeight: 700, color: audit.exit3Yr.eligible ? '#059669' : 'var(--muted)' }}>
                              {audit.totalCredits} cr &bull; {audit.exit3Yr.eligible ? '3-Yr Exit ✓' : audit.exit3Yr.provisional ? '3-Yr Exit provisional' : `${audit.exit3Yr.creditsRemaining} cr to ${(audit.appliedRules || rulesConfig.baseRules).EXIT_3YR_MIN_CREDITS}`}
                            </div>
                            <div style={{ display: 'flex', gap: '4px', flexWrap: 'wrap' }}>
                              {audit.honoursEntry.eligible && (
                                <span style={{ padding: '1px 6px', borderRadius: '4px', backgroundColor: 'rgba(2, 132, 199, 0.12)', color: '#0284c7', fontWeight: 700 }}>
                                  Honours
                                </span>
                              )}
                              {audit.honoursResearchEntry.eligible && (
                                <span style={{ padding: '1px 6px', borderRadius: '4px', backgroundColor: 'rgba(124, 58, 237, 0.12)', color: '#7c3aed', fontWeight: 700 }}>
                                  Research ≥75%
                                </span>
                              )}
                              {audit.exit4Yr.eligible && (
                                <span style={{ padding: '1px 6px', borderRadius: '4px', backgroundColor: 'rgba(16, 185, 129, 0.12)', color: '#059669', fontWeight: 700 }}>
                                  4-Yr Exit ✓
                                </span>
                              )}
                            </div>
                          </div>
                        ) : '-'}
                      </td>
                      <td style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)', maxWidth: '520px' }}>
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                          {st.termsBreakdown.map((tb) => (
                            <div key={tb.programTermName} style={{ fontSize: '11.5px', lineHeight: 1.45 }}>
                              <strong style={{ color: 'var(--accent-glow, var(--accent))' }}>[{tb.semesterBadge}]</strong>{' '}
                              {tb.courses.map((c) => `${c.courseCode}${c.courseName ? ` (${c.courseName})` : ''}`).join(', ')}
                            </div>
                          ))}
                        </div>
                      </td>
                      <td style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)', textAlign: 'right' }}>
                        <button
                          type="button"
                          style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }}
                          onClick={() => setSelectedStudentKey(st.studentKey)}
                        >
                          <Eye size={12} /> Inspect
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </section>
        )}

        {/* Pagination Bar */}
        {filteredStudents.length > pageSize && (
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '12.5px', color: 'var(--muted)' }}>
              <span>Rows per page:</span>
              <select
                value={pageSize}
                onChange={(e) => { setPageSize(Number(e.target.value)); setPage(1); }}
                style={{ ...styles.input, padding: '5px 8px', fontSize: '12px' }}
              >
                <option value={25}>25</option>
                <option value={50}>50</option>
                <option value={100}>100</option>
              </select>
              <span>
                Page <strong>{safePage}</strong> of <strong>{totalPages}</strong>
              </span>
            </div>

            <div style={{ display: 'flex', gap: '6px' }}>
              <button
                type="button"
                style={{ ...styles.btn, opacity: safePage <= 1 ? 0.45 : 1 }}
                disabled={safePage <= 1}
                onClick={() => setPage((p) => Math.max(1, p - 1))}
              >
                <ChevronLeft size={14} /> Prev
              </button>
              <button
                type="button"
                style={{ ...styles.btn, opacity: safePage >= totalPages ? 0.45 : 1 }}
                disabled={safePage >= totalPages}
                onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
              >
                Next <ChevronRight size={14} />
              </button>
            </div>
          </div>
        )}
      </main>

      {/* Bulk Add / Paste Modal */}
      {bulkAddOpen && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(7, 12, 20, 0.68)',
            backdropFilter: 'blur(4px)',
            zIndex: 3500,
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            padding: '16px'
          }}
          onClick={() => setBulkAddOpen(false)}
        >
          <div
            style={{
              backgroundColor: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '16px',
              width: '860px',
              maxWidth: '96vw',
              maxHeight: '90vh',
              display: 'flex',
              flexDirection: 'column',
              overflow: 'hidden',
              boxShadow: '0 24px 60px rgba(0,0,0,0.35)'
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <div style={{
              padding: '15px 20px',
              borderBottom: '1px solid var(--line)',
              backgroundColor: 'var(--surface-subtle, var(--bg))',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center'
            }}>
              <div>
                <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 800 }}>
                  Bulk Add / Paste Student Course Records (Local Vault)
                </h3>
                <p style={{ margin: '2px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                  Append rows directly from Excel clipboard or insert an individual student course entry.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setBulkAddOpen(false)}
                style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '4px' }}
              >
                <X size={19} />
              </button>
            </div>

            <div style={{ padding: '10px 20px', borderBottom: '1px solid var(--line)', display: 'flex', gap: '8px' }}>
              <button
                type="button"
                onClick={() => setBulkAddTab('paste')}
                style={{
                  ...styles.btn,
                  backgroundColor: bulkAddTab === 'paste' ? 'var(--accent)' : 'var(--bg)',
                  color: bulkAddTab === 'paste' ? '#ffffff' : 'var(--ink)',
                  borderColor: bulkAddTab === 'paste' ? 'var(--accent)' : 'var(--line)'
                }}
              >
                Bulk Paste from Excel / CSV
              </button>
              <button
                type="button"
                onClick={() => setBulkAddTab('single')}
                style={{
                  ...styles.btn,
                  backgroundColor: bulkAddTab === 'single' ? 'var(--accent)' : 'var(--bg)',
                  color: bulkAddTab === 'single' ? '#ffffff' : 'var(--ink)',
                  borderColor: bulkAddTab === 'single' ? 'var(--accent)' : 'var(--line)'
                }}
              >
                Single Course Entry
              </button>
            </div>

            {bulkAddTab === 'paste' ? (
              <div style={{ padding: '18px 20px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '12px', flex: 1 }}>
                <div style={{ fontSize: '12.5px', color: 'var(--muted)', lineHeight: 1.5 }}>
                  Copy rows from Excel (including or excluding the 20-column header row) and paste below. Existing saved records remain untouched; duplicates are automatically skipped.
                </div>
                <textarea
                  rows={10}
                  value={pasteText}
                  onChange={(e) => setPasteText(e.target.value)}
                  placeholder="Paste tab-separated rows from Excel or comma-separated CSV rows here..."
                  style={{
                    ...styles.input,
                    width: '100%',
                    fontFamily: 'monospace',
                    fontSize: '12px',
                    resize: 'vertical'
                  }}
                />
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px' }}>
                  <span style={{ fontSize: '12.5px', fontWeight: 700, color: parsedPastePreview.length > 0 ? '#059669' : 'var(--muted)' }}>
                    Detected {parsedPastePreview.length.toLocaleString()} valid course entries ready to save
                  </span>
                  <div style={{ display: 'flex', gap: '8px' }}>
                    <button type="button" style={styles.btn} onClick={() => setBulkAddOpen(false)}>Cancel</button>
                    <button
                      type="button"
                      disabled={parsedPastePreview.length === 0}
                      style={{ ...styles.primaryBtn, opacity: parsedPastePreview.length === 0 ? 0.5 : 1 }}
                      onClick={handleSaveBulkPaste}
                    >
                      <HardDrive size={14} /> Save {parsedPastePreview.length} Rows Locally
                    </button>
                  </div>
                </div>
              </div>
            ) : (
              <form onSubmit={handleSaveManualEntry} style={{ padding: '18px 20px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '12px', flex: 1 }}>
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(220px, 1fr))', gap: '10px' }}>
                  <div>
                    <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 700, marginBottom: '4px' }}>PRN *</label>
                    <input
                      type="text"
                      required
                      value={manualForm.prn}
                      onChange={(e) => setManualForm((p) => ({ ...p, prn: e.target.value }))}
                      style={{ ...styles.input, width: '100%' }}
                      placeholder="e.g. 2025012600001001"
                    />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 700, marginBottom: '4px' }}>Seat Number *</label>
                    <input
                      type="text"
                      required
                      value={manualForm.seatNumber}
                      onChange={(e) => setManualForm((p) => ({ ...p, seatNumber: e.target.value }))}
                      style={{ ...styles.input, width: '100%' }}
                      placeholder="e.g. 2500101"
                    />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 700, marginBottom: '4px' }}>Course Code *</label>
                    <input
                      type="text"
                      required
                      value={manualForm.courseCode}
                      onChange={(e) => setManualForm((p) => ({ ...p, courseCode: e.target.value }))}
                      style={{ ...styles.input, width: '100%' }}
                      placeholder="e.g. KU1DSCCOM101"
                    />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 700, marginBottom: '4px' }}>Course Name</label>
                    <input
                      type="text"
                      value={manualForm.courseName}
                      onChange={(e) => setManualForm((p) => ({ ...p, courseName: e.target.value }))}
                      style={{ ...styles.input, width: '100%' }}
                      placeholder="e.g. Principles of Management"
                    />
                  </div>
                  <div style={{ gridColumn: '1 / -1' }}>
                    <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 700, marginBottom: '4px' }}>Program Term Name *</label>
                    <input
                      type="text"
                      required
                      value={manualForm.programTermName}
                      onChange={(e) => setManualForm((p) => ({ ...p, programTermName: e.target.value }))}
                      style={{ ...styles.input, width: '100%' }}
                      placeholder="e.g. Bachelor of Commerce(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
                    />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 700, marginBottom: '4px' }}>Faculty</label>
                    <input
                      type="text"
                      value={manualForm.faculty}
                      onChange={(e) => setManualForm((p) => ({ ...p, faculty: e.target.value }))}
                      style={{ ...styles.input, width: '100%' }}
                    />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 700, marginBottom: '4px' }}>Bundle Number</label>
                    <input
                      type="text"
                      value={manualForm.bundleNumber}
                      onChange={(e) => setManualForm((p) => ({ ...p, bundleNumber: e.target.value }))}
                      style={{ ...styles.input, width: '100%' }}
                    />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 700, marginBottom: '4px' }}>Marks</label>
                    <input
                      type="text"
                      value={manualForm.marks}
                      onChange={(e) => setManualForm((p) => ({ ...p, marks: e.target.value }))}
                      style={{ ...styles.input, width: '100%' }}
                    />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 700, marginBottom: '4px' }}>Remark</label>
                    <input
                      type="text"
                      value={manualForm.remark}
                      onChange={(e) => setManualForm((p) => ({ ...p, remark: e.target.value }))}
                      style={{ ...styles.input, width: '100%' }}
                    />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 700, marginBottom: '4px' }}>Assessment Type</label>
                    <input
                      type="text"
                      value={manualForm.assessmentType}
                      onChange={(e) => setManualForm((p) => ({ ...p, assessmentType: e.target.value }))}
                      style={{ ...styles.input, width: '100%' }}
                      placeholder="ESE / CE"
                    />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 700, marginBottom: '4px' }}>ADEC Name</label>
                    <input
                      type="text"
                      value={manualForm.adecName}
                      onChange={(e) => setManualForm((p) => ({ ...p, adecName: e.target.value }))}
                      style={{ ...styles.input, width: '100%' }}
                    />
                  </div>
                </div>
                <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '8px', marginTop: '6px' }}>
                  <button type="button" style={styles.btn} onClick={() => setBulkAddOpen(false)}>Cancel</button>
                  <button type="submit" style={styles.primaryBtn}>
                    <HardDrive size={14} /> Save Entry Locally
                  </button>
                </div>
              </form>
            )}
          </div>
        </div>
      )}

      {/* Single Student Full Transcript Modal (with per-row delete) */}
      {selectedStudent && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(7, 12, 20, 0.68)',
            backdropFilter: 'blur(4px)',
            zIndex: 3500,
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            padding: '16px'
          }}
          onClick={() => setSelectedStudentKey(null)}
        >
          <div
            style={{
              backgroundColor: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '16px',
              width: '1080px',
              maxWidth: '96vw',
              maxHeight: '90vh',
              display: 'flex',
              flexDirection: 'column',
              overflow: 'hidden',
              boxShadow: '0 24px 60px rgba(0,0,0,0.35)'
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <div style={{
              padding: '15px 20px',
              borderBottom: '1px solid var(--line)',
              backgroundColor: 'var(--surface-subtle, var(--bg))',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              gap: '12px',
              flexShrink: 0
            }}>
              <div>
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                  <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 800 }}>
                    Student Course History — PRN: {selectedStudent.prn || 'N/A'} | Seat No: {selectedStudent.seatNumbers.join(', ') || 'N/A'}
                  </h3>
                  {selectedStudentAudit && (() => {
                    const tagSty = getProgrammeTagStyle(selectedStudentAudit.programmeTag, rulesConfig);
                    return (
                      <span style={{
                        padding: '3px 10px',
                        borderRadius: '999px',
                        backgroundColor: tagSty.bg,
                        border: `1px solid ${tagSty.border}`,
                        color: tagSty.color,
                        fontWeight: 800,
                        fontSize: '11.5px'
                      }}>
                        {selectedStudentAudit.programmeTag}
                      </span>
                    );
                  })()}
                </div>
                <p style={{ margin: '2px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                  {selectedStudent.totalTerms} Programme Terms &bull; {selectedStudent.totalCourses} Unique Courses &bull; {selectedStudent.totalEntries} Assessment Entries
                </p>
              </div>
              <button
                type="button"
                onClick={() => setSelectedStudentKey(null)}
                style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '4px' }}
              >
                <X size={19} />
              </button>
            </div>

            <div style={{ padding: '18px 20px', overflowY: 'auto', flex: 1, minHeight: 0 }}>
              {/* College, Seat Number Decoding & Transfer Timeline */}
              {selectedStudentAudit?.transferInfo?.distinctSeats?.length > 0 && (
                <div style={{
                  border: selectedStudentAudit.transferInfo.hasAnyTransfer
                    ? '1px solid rgba(245, 158, 11, 0.45)'
                    : '1px solid var(--line)',
                  borderRadius: '12px',
                  padding: '13px 16px',
                  marginBottom: '16px',
                  backgroundColor: selectedStudentAudit.transferInfo.hasAnyTransfer
                    ? 'rgba(245, 158, 11, 0.06)'
                    : 'var(--bg)',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: '10px'
                }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
                    <div>
                      <div style={{ fontSize: '13px', fontWeight: 800, color: 'var(--ink)', display: 'flex', alignItems: 'center', gap: '6px' }}>
                        <Building2 size={15} color="#0f766e" /> College &amp; Seat Transfer Profile
                      </div>
                      <div style={{ fontSize: '11px', color: 'var(--muted)', marginTop: '2px' }}>
                        Seat format: <code>College</code> + <code>Year</code> + <code>Subject</code> + <code>Mode</code> + <code>Roll</code> (e.g. <code>SS24BOTR910</code> → College <strong>SS</strong>, Year <strong>2024</strong>, Programme <strong>Botany</strong>)
                      </div>
                    </div>
                    <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
                      {selectedStudentAudit.transferInfo.hasCollegeTransfer && (
                        <span style={{ padding: '3px 9px', borderRadius: '999px', backgroundColor: 'rgba(245, 158, 11, 0.16)', color: 'var(--warning-ink)', fontSize: '11px', fontWeight: 800 }}>
                          College Transfer: {selectedStudentAudit.transferInfo.collegeTransferPath}
                        </span>
                      )}
                      {selectedStudentAudit.transferInfo.hasProgrammeChange && (
                        <span style={{ padding: '3px 9px', borderRadius: '999px', backgroundColor: 'rgba(225, 29, 72, 0.14)', color: 'var(--rose-ink)', fontSize: '11px', fontWeight: 800 }}>
                          Programme Change: {selectedStudentAudit.transferInfo.programmeChangePath}
                        </span>
                      )}
                    </div>
                  </div>

                  <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                    {selectedStudentAudit.transferInfo.distinctSeats.map((s, idx) => (
                      <div
                        key={`${s.raw}_${idx}`}
                        style={{
                          padding: '8px 11px',
                          borderRadius: '9px',
                          backgroundColor: 'var(--panel)',
                          border: '1px solid var(--line)',
                          fontSize: '11.5px',
                          minWidth: '220px'
                        }}
                      >
                        <div style={{ display: 'flex', alignItems: 'center', gap: '6px', marginBottom: '3px' }}>
                          <code style={{ fontWeight: 800, color: 'var(--accent)', fontSize: '12px' }}>{s.raw}</code>
                          {s.semesterBadge && (
                            <span style={{ padding: '1px 6px', borderRadius: '999px', backgroundColor: 'var(--surface-subtle)', color: 'var(--muted)', fontSize: '10px', fontWeight: 700 }}>
                              {s.semesterBadge}
                            </span>
                          )}
                        </div>
                        {s.parsed ? (
                          <div style={{ color: 'var(--muted)', lineHeight: 1.45 }}>
                            <div>College: <strong style={{ color: 'var(--ink)' }}>{s.collegeLabel}</strong></div>
                            <div>
                              Programme: <strong style={{ color: 'var(--ink)' }}>{s.programmeLabel}</strong>
                              {s.admissionYear ? ` · Batch ${s.admissionYear}` : ''}
                              {s.modeLabel ? ` · ${s.modeLabel}` : ''}
                            </div>
                          </div>
                        ) : (
                          <div style={{ color: 'var(--muted)' }}>Legacy / non-standard seat format</div>
                        )}
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {/* Programme-Course Restriction & University Permission Card (Student Detail Modal) */}
              {selectedStudentAudit?.courseRestrictions?.hasAnyFlag && (
                <div style={{
                  border: `1px solid ${selectedStudentAudit.courseRestrictions.hasUnpermittedViolation ? 'rgba(225, 29, 72, 0.35)' : 'rgba(5, 150, 105, 0.35)'}`,
                  borderRadius: '12px',
                  padding: '13px 16px',
                  marginBottom: '14px',
                  backgroundColor: selectedStudentAudit.courseRestrictions.hasUnpermittedViolation ? 'rgba(225, 29, 72, 0.06)' : 'rgba(5, 150, 105, 0.06)',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: '8px'
                }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
                    <div style={{
                      display: 'flex',
                      alignItems: 'center',
                      gap: '7px',
                      fontSize: '13px',
                      fontWeight: 800,
                      color: selectedStudentAudit.courseRestrictions.hasUnpermittedViolation ? 'var(--rose-ink)' : 'var(--success-ink)'
                    }}>
                      {selectedStudentAudit.courseRestrictions.hasUnpermittedViolation
                        ? <ShieldAlert size={16} />
                        : <ShieldCheck size={16} />}
                      <span>
                        {selectedStudentAudit.courseRestrictions.hasUnpermittedViolation
                          ? 'Programme–Course Restriction Flagged (No University Permission)'
                          : 'University Permission Flagged Against PRN'}
                      </span>
                    </div>
                    <button
                      type="button"
                      style={{ ...styles.btn, padding: '4px 10px', fontSize: '11.5px' }}
                      onClick={() => {
                        const primaryFlag =
                          selectedStudentAudit.courseRestrictions.flags.find((f) => !f.hasUniversityPermission) ||
                          selectedStudentAudit.courseRestrictions.flags[0];
                        openPermissionModalForStudent(selectedStudent.prn, primaryFlag?.ruleId, primaryFlag?.permission || null);
                      }}
                    >
                      <ShieldCheck size={12} />
                      {selectedStudentAudit.courseRestrictions.hasUnpermittedViolation ? 'Grant University Permission' : 'Edit / Revoke Permission'}
                    </button>
                  </div>
                  {selectedStudentAudit.courseRestrictions.flags.map((flag) => (
                    <div
                      key={flag.ruleId}
                      style={{
                        backgroundColor: 'var(--panel)',
                        border: '1px solid var(--line)',
                        borderRadius: '9px',
                        padding: '9px 12px',
                        fontSize: '12px'
                      }}
                    >
                      <div style={{ fontWeight: 700, color: 'var(--ink)', display: 'flex', alignItems: 'center', flexWrap: 'wrap', gap: '6px' }}>
                        <span>{flag.ruleName} {flag.clauseLabel ? `(${flag.clauseLabel})` : ''}</span>
                        {Array.isArray(flag.conflictPairs) && flag.conflictPairs.length > 0 && (
                          <span style={{
                            padding: '1px 7px',
                            borderRadius: '999px',
                            fontSize: '10.5px',
                            fontWeight: 800,
                            backgroundColor: flag.hasUniversityPermission ? 'rgba(5, 150, 105, 0.14)' : 'rgba(225, 29, 72, 0.13)',
                            color: flag.hasUniversityPermission ? '#047857' : '#be123c'
                          }}>
                            {flag.conflictPairs.join(', ')}
                          </span>
                        )}
                      </div>
                      {flag.note && (
                        <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '2px' }}>{flag.note}</div>
                      )}
                      <div style={{ marginTop: '6px', display: 'flex', flexWrap: 'wrap', gap: '6px' }}>
                        {flag.flaggedCourses.map((fc) => (
                          <span
                            key={fc.normalizedCode}
                            style={{
                              padding: '2px 8px',
                              borderRadius: '999px',
                              fontSize: '11px',
                              fontWeight: 700,
                              backgroundColor: flag.hasUniversityPermission ? 'rgba(5, 150, 105, 0.14)' : 'rgba(225, 29, 72, 0.13)',
                              color: flag.hasUniversityPermission ? '#047857' : '#be123c'
                            }}
                          >
                            {fc.courseCode} {fc.courseName ? `— ${fc.courseName}` : ''}
                            {fc.semester > 0 ? ` [Sem ${fc.semester}]` : ''}
                          </span>
                        ))}
                      </div>
                      {flag.hasUniversityPermission && flag.permission && (
                        <div style={{ marginTop: '6px', fontSize: '11.5px', color: 'var(--success-ink)', fontWeight: 700 }}>
                          PRN Exemption Recorded
                          {flag.permission.orderRef ? ` · Order/UO Ref: ${flag.permission.orderRef}` : ''}
                          {flag.permission.note ? ` · ${flag.permission.note}` : ''}
                        </div>
                      )}
                    </div>
                  ))}
                </div>
              )}

              {/* Semester-wise paper counts (Student Detail Modal) */}
              {selectedStudentAudit?.semesterPaperStatus?.semesters.length > 0 && (
                <div style={{
                  border: `1px solid ${selectedStudentAudit.semesterPaperStatus.hasViolation ? 'rgba(217, 119, 6, 0.4)' : 'rgba(5, 150, 105, 0.35)'}`,
                  borderRadius: '12px',
                  padding: '12px 14px',
                  marginBottom: '16px',
                  backgroundColor: 'var(--bg)',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: '7px',
                  fontSize: '12px'
                }}>
                  <div style={{ fontWeight: 800, color: 'var(--ink)' }}>Semester-Wise Paper Counts (taken / required)</div>
                  {selectedStudentAudit.semesterPaperStatus.semesters.map((row) => (
                    <div key={row.semester} style={{ display: 'flex', flexWrap: 'wrap', gap: '6px', alignItems: 'center' }}>
                      <span style={{ fontWeight: 700, color: 'var(--muted)', minWidth: '48px' }}>Sem {row.semester}</span>
                      {row.checks.map((c) => (
                        <span
                          key={c.category}
                          style={{
                            padding: '2px 8px',
                            borderRadius: '999px',
                            fontSize: '11px',
                            fontWeight: 700,
                            backgroundColor: c.met ? 'rgba(5, 150, 105, 0.14)' : 'rgba(217, 119, 6, 0.14)',
                            color: c.met ? 'var(--success-ink)' : 'var(--warning-ink)'
                          }}
                        >
                          {c.category} {c.taken}/{c.required}
                          {c.allowedBy ? ` · allowed: ${c.allowedBy}` : c.shortBy > 0 ? ` · ${c.shortBy} short` : c.excessBy > 0 ? ` · ${c.excessBy} extra` : ' ✓'}
                        </span>
                      ))}
                    </div>
                  ))}
                  {selectedStudentAudit.creditWaiverText && (
                    <div style={{ fontWeight: 700, color: 'var(--success-ink)' }}>{selectedStudentAudit.creditWaiverText}</div>
                  )}
                  {selectedStudentAudit.semesterPaperStatus.unknownSemesterCount > 0 && (
                    <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                      {selectedStudentAudit.semesterPaperStatus.unknownSemesterCount} paper(s) not counted because their semester could not be identified.
                    </div>
                  )}
                </div>
              )}

              {/* Full Kannur University FYUGP Degree Exit & 4th-Year Progression Audit */}
              {selectedStudentAudit && (
                <div style={{
                  border: '1px solid var(--line)',
                  borderRadius: '12px',
                  padding: '14px 16px',
                  marginBottom: '16px',
                  backgroundColor: 'var(--bg)',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: '12px'
                }}>
                  {/* Unified Top Degree Exit Audit Summary Card (University, Pathway, Exit Badges + Major & Minor Identification) */}
                  <div style={{
                    backgroundColor: 'var(--panel)',
                    border: '1px solid rgba(79, 70, 229, 0.25)',
                    borderRadius: '11px',
                    padding: '12px 14px',
                    display: 'flex',
                    flexDirection: 'column',
                    gap: '10px'
                  }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
                      <div>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                          <div style={{ fontSize: '13.5px', fontWeight: 800, color: 'var(--ink)' }}>
                            {selectedStudentAudit.universityName || 'University'} · {selectedStudentAudit.programmeTag} Degree Exit Audit
                          </div>
                          <span style={{
                            padding: '2px 8px',
                            borderRadius: '999px',
                            fontSize: '10.5px',
                            fontWeight: 800,
                            backgroundColor: selectedStudentAudit.hasCustomStreamOverride ? 'rgba(13, 148, 136, 0.14)' : 'var(--bg)',
                            border: `1px solid ${selectedStudentAudit.hasCustomStreamOverride ? 'rgba(13, 148, 136, 0.4)' : 'var(--line)'}`,
                            color: selectedStudentAudit.hasCustomStreamOverride ? '#0f766e' : 'var(--muted)'
                          }}>
                            {selectedStudentAudit.hasCustomStreamOverride
                              ? `Rules: ${selectedStudentAudit.programmeTag} Custom Override`
                              : `Rules: Base Config (${selectedStudentAudit.programmeTag})`}
                          </span>
                          <button
                            type="button"
                            onClick={() => setRulesModalOpen(true)}
                            style={{
                              ...styles.btn,
                              padding: '2px 8px',
                              fontSize: '10.5px',
                              borderColor: '#0d9488',
                              color: '#0d9488'
                            }}
                          >
                            <SlidersHorizontal size={11} /> Edit Rules
                          </button>
                        </div>
                        <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '3px' }}>
                          Pathway: <strong>{selectedStudentAudit.detectedPathway}</strong>
                          {' '}(from the papers selected, passed or not)
                          {selectedStudentAudit.admissionYear ? ` · Admission: ${selectedStudentAudit.admissionYear} (Max ${selectedStudentRules.MAX_YEARS_DURATION}-Yr Limit: ${selectedStudentAudit.maxCompletionYear})` : ''}
                          {selectedStudentAudit.cumulativePercent !== null ? ` · Sem 1–6 Score: ${formatScore(selectedStudentAudit)}` : ''}
                        </div>
                      </div>
                      <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
                        <span style={{
                          padding: '4px 10px',
                          borderRadius: '999px',
                          fontSize: '11.5px',
                          fontWeight: 800,
                          backgroundColor: selectedStudentAudit.exit3Yr.eligible ? 'rgba(16, 185, 129, 0.15)' : 'rgba(245, 158, 11, 0.14)',
                          color: selectedStudentAudit.exit3Yr.eligible ? '#059669' : '#b45309'
                        }}>
                          3-Yr Exit: {selectedStudentAudit.exit3Yr.eligible
                            ? (selectedStudentAudit.exit3Yr.fastTrackEligible
                                ? `ELIGIBLE (Fast-Track ≤${selectedStudentRules.FAST_TRACK_3YR_SEMESTERS ?? 5} Sem)`
                                : 'ELIGIBLE')
                            : selectedStudentAudit.exit3Yr.provisional ? 'PROVISIONAL (results awaited)' : `${selectedStudentAudit.sem1to6Credits}/${selectedStudentRules.EXIT_3YR_MIN_CREDITS} cr`}
                        </span>
                        {selectedStudentRules.ENABLE_4YR_EXIT !== false && (
                          <span style={{
                            padding: '4px 10px',
                            borderRadius: '999px',
                            fontSize: '11.5px',
                            fontWeight: 800,
                            backgroundColor: selectedStudentAudit.exit4Yr.eligible ? 'rgba(16, 185, 129, 0.15)' : 'rgba(100, 116, 139, 0.14)',
                            color: selectedStudentAudit.exit4Yr.eligible ? '#059669' : 'var(--muted)'
                          }}>
                            4-Yr Exit: {selectedStudentAudit.exit4Yr.eligible
                              ? (selectedStudentAudit.exit4Yr.fastTrackEligible
                                  ? `ELIGIBLE (Fast-Track ≤${selectedStudentRules.FAST_TRACK_4YR_SEMESTERS ?? selectedStudentRules.FAST_TRACK_SEMESTERS ?? 7} Sem)`
                                  : 'ELIGIBLE')
                              : selectedStudentAudit.exit4Yr.provisional ? 'PROVISIONAL (results awaited)' : `${selectedStudentAudit.totalCredits}/${selectedStudentRules.EXIT_4YR_MIN_CREDITS} cr`}
                          </span>
                        )}
                      </div>
                    </div>

                    {/* Major & Minor Identification integrated directly inside the top Degree Exit Audit card */}
                    <div style={{
                      borderTop: '1px solid var(--line)',
                      paddingTop: '9px',
                      display: 'flex',
                      flexDirection: 'column',
                      gap: '7px'
                    }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '6px' }}>
                        <div style={{ fontSize: '12px', fontWeight: 800, color: 'var(--ink)' }}>
                          Major &amp; Minor Identification (Derived from DSC / DSE Subject Codes)
                        </div>
                        <span style={{ fontSize: '10.5px', color: 'var(--muted)' }}>
                          Code format: <code>{selectedStudentAudit.coursePrefixHint || 'KU'}</code> + <code>Sem</code> + <code>Category</code> + <code>Subject</code> + <code>Level</code>
                        </span>
                      </div>
                      {selectedStudentAudit.disciplines.length > 0 ? (
                        <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                          {selectedStudentAudit.disciplines.map((d) => {
                            const isMajorRole = d.role.startsWith('Major');
                            const isMinorRole = d.role.startsWith('Minor');
                            return (
                              <div
                                key={d.subjectCode}
                                style={{
                                  padding: '7px 11px',
                                  borderRadius: '9px',
                                  border: isMajorRole
                                    ? '1px solid rgba(79, 70, 229, 0.38)'
                                    : isMinorRole
                                      ? '1px solid rgba(13, 148, 136, 0.38)'
                                      : '1px solid var(--line)',
                                  backgroundColor: isMajorRole
                                    ? 'rgba(79, 70, 229, 0.09)'
                                    : isMinorRole
                                      ? 'rgba(13, 148, 136, 0.09)'
                                      : 'var(--bg)',
                                  fontSize: '11.5px',
                                  minWidth: '205px'
                                }}
                              >
                                <div style={{ display: 'flex', alignItems: 'center', gap: '6px', marginBottom: '2px' }}>
                                  <span style={{
                                    padding: '1px 7px',
                                    borderRadius: '999px',
                                    fontSize: '10px',
                                    fontWeight: 800,
                                    backgroundColor: isMajorRole ? '#4338ca' : isMinorRole ? '#0f766e' : 'var(--muted)',
                                    color: '#ffffff'
                                  }}>
                                    {d.role}
                                  </span>
                                  <strong style={{ color: 'var(--ink)' }}>{d.subjectLabel}</strong>
                                </div>
                                <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                                  <strong>{d.credits} cr</strong> · {d.dscCount} DSC{d.dseCount > 0 ? ` + ${d.dseCount} DSE` : ''} · L{selectedStudentAudit.level300Min || 300}+: {d.level300PlusCount}
                                  {d.semesters.length > 0 ? ` · Sem ${d.semesters.join(',')}` : ''}
                                </div>
                              </div>
                            );
                          })}
                        </div>
                      ) : (
                        <div style={{ fontSize: '11.5px', color: 'var(--muted)' }}>
                          No DSC/DSE discipline courses detected yet for this student.
                        </div>
                      )}
                    </div>
                  </div>

                  {/* Configured Regulation Requirements Checklist */}
                  <div style={{
                    backgroundColor: 'var(--panel)',
                    border: '1px solid var(--line)',
                    borderRadius: '10px',
                    overflowX: 'auto'
                  }}>
                    <div style={{
                      padding: '8px 12px',
                      borderBottom: '1px solid var(--line)',
                      backgroundColor: 'var(--surface-subtle, var(--bg))',
                      fontSize: '12px',
                      fontWeight: 800,
                      color: 'var(--ink)',
                      display: 'flex',
                      justifyContent: 'space-between',
                      alignItems: 'center',
                      flexWrap: 'wrap',
                      gap: '6px'
                    }}>
                      <span>Requirements Checklist (Based on Active {selectedStudentAudit.programmeTag} Configuration)</span>
                      <span style={{ fontSize: '10.5px', fontWeight: 600, color: 'var(--muted)' }}>
                        Course Weights: Foundation = {selectedStudentRules.FOUNDATION_COURSE_CREDITS} cr · Discipline = {selectedStudentRules.DISCIPLINE_COURSE_CREDITS} cr · Internship = {selectedStudentRules.INTERNSHIP_CREDITS} cr
                      </span>
                    </div>
                    <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '11.5px', textAlign: 'left' }}>
                      <thead>
                        <tr style={{ backgroundColor: 'var(--bg)', borderBottom: '1px solid var(--line)' }}>
                          <th style={{ padding: '7px 12px', fontSize: '10.5px', color: 'var(--muted)', textTransform: 'uppercase' }}>Requirement</th>
                          <th style={{ padding: '7px 12px', fontSize: '10.5px', color: 'var(--muted)', textTransform: 'uppercase' }}>Required (Configured Rule)</th>
                          <th style={{ padding: '7px 12px', fontSize: '10.5px', color: 'var(--muted)', textTransform: 'uppercase' }}>Student Earned</th>
                          <th style={{ padding: '7px 12px', fontSize: '10.5px', color: 'var(--muted)', textTransform: 'uppercase', textAlign: 'right' }}>Status / Remaining</th>
                        </tr>
                      </thead>
                      <tbody>
                        {selectedStudentChecklist.map((row) => {
                          const isGood = row.status === 'met' || row.status === 'exempt';
                          const isBad = row.status === 'exceeds';
                          const isPending = row.status === 'pending';
                          return (
                            <tr key={row.key} style={{ borderBottom: '1px solid var(--line)' }}>
                              <td style={{ padding: '7px 12px', fontWeight: 700, color: 'var(--ink)', whiteSpace: 'nowrap' }}>{row.label}</td>
                              <td style={{ padding: '7px 12px', color: 'var(--muted)' }}>{row.required}</td>
                              <td style={{ padding: '7px 12px', fontWeight: 700, color: 'var(--ink)' }}>{row.earned}</td>
                              <td style={{ padding: '7px 12px', textAlign: 'right', whiteSpace: 'nowrap' }}>
                                <span style={{
                                  display: 'inline-block',
                                  padding: '2px 8px',
                                  borderRadius: '999px',
                                  fontSize: '10.5px',
                                  fontWeight: 800,
                                  backgroundColor: isGood
                                    ? 'rgba(16, 185, 129, 0.14)'
                                    : isBad
                                      ? 'rgba(239, 68, 68, 0.14)'
                                      : isPending
                                        ? 'rgba(100, 116, 139, 0.14)'
                                        : 'rgba(245, 158, 11, 0.15)',
                                  color: isGood ? '#059669' : isBad ? '#dc2626' : isPending ? 'var(--muted)' : '#b45309'
                                }}>
                                  {row.statusText}
                                </span>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>

                  {/* Credit Breakdown Grid */}
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '10px', fontSize: '11.5px' }}>
                    <div style={{ backgroundColor: 'var(--panel)', border: '1px solid var(--line)', borderRadius: '10px', padding: '10px 12px' }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px', flexWrap: 'wrap', marginBottom: '5px' }}>
                        <div style={{ fontWeight: 800, color: 'var(--ink)' }}>
                          General Foundation
                        </div>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '4px', flexWrap: 'wrap' }}>
                          <span style={{
                            padding: '1px 7px',
                            borderRadius: '999px',
                            fontSize: '10.5px',
                            fontWeight: 800,
                            backgroundColor: selectedStudentAudit.foundationShortfallCredits === 0 ? 'rgba(16, 185, 129, 0.14)' : 'rgba(245, 158, 11, 0.15)',
                            color: selectedStudentAudit.foundationShortfallCredits === 0 ? '#059669' : '#b45309'
                          }}>
                            {selectedStudentAudit.foundationRequiredEarned}/{selectedStudentRules.FOUNDATION_TOTAL_CREDITS} req cr
                          </span>
                          {selectedStudentAudit.foundationExtraCredits > 0 && (
                            <span style={{
                              padding: '1px 7px',
                              borderRadius: '999px',
                              fontSize: '10.5px',
                              fontWeight: 700,
                              backgroundColor: 'rgba(2, 132, 199, 0.12)',
                              color: 'var(--info-ink)'
                            }}>
                              +{selectedStudentAudit.foundationExtraCredits} extra
                            </span>
                          )}
                          <button
                            type="button"
                            onClick={() =>
                              setFoundationCodesStudentKey((prev) =>
                                prev === selectedStudentKey ? null : selectedStudentKey
                              )
                            }
                            style={{
                              background: 'var(--bg)',
                              border: '1px solid var(--line)',
                              borderRadius: '6px',
                              padding: '1px 6px',
                              fontSize: '10px',
                              fontWeight: 700,
                              color: 'var(--muted)',
                              cursor: 'pointer'
                            }}
                          >
                            {showFoundationCourseCodes ? 'Hide Codes' : 'Codes'}
                          </button>
                        </div>
                      </div>
                      <div style={{ fontSize: '10.5px', color: 'var(--muted)', marginBottom: '6px' }}>
                        Total earned: <strong style={{ color: 'var(--ink)' }}>{selectedStudentAudit.foundationTotal} cr</strong> · {selectedStudentAudit.foundationCoursesCount ?? 0} course(s)
                        {selectedStudentAudit.foundationShortfallCredits > 0 && (
                          <span style={{ color: 'var(--warning-ink)', fontWeight: 700 }}>
                            {' '}· Short {selectedStudentAudit.foundationShortfallCredits} cr
                          </span>
                        )}
                      </div>
                      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '5px', color: 'var(--muted)' }}>
                        {(selectedStudentAudit.foundationCategories || []).map((fc) => {
                          const earned = fc.earned ?? selectedStudentAudit.foundationCredits?.[fc.code] ?? 0;
                          const shortfall = fc.shortfallCredits ?? Math.max(0, fc.minCredits - earned);
                          const extra = fc.extraCredits ?? Math.max(0, earned - fc.minCredits);
                          const count = fc.count ?? selectedStudentAudit.foundationCounts?.[fc.code] ?? 0;
                          return (
                            <div
                              key={fc.code}
                              style={{
                                display: 'flex',
                                alignItems: 'center',
                                justifyContent: 'space-between',
                                gap: '4px',
                                padding: '3px 6px',
                                borderRadius: '6px',
                                backgroundColor: shortfall > 0 ? 'rgba(245, 158, 11, 0.1)' : 'var(--bg)',
                                border: `1px solid ${shortfall > 0 ? 'rgba(245, 158, 11, 0.3)' : 'var(--line)'}`
                              }}
                            >
                              <span>
                                {fc.code}:{' '}
                                <strong style={{ color: shortfall > 0 ? '#b45309' : '#059669' }}>
                                  {earned}/{fc.minCredits} cr
                                </strong>
                                <span style={{ fontSize: '10px', color: 'var(--muted)' }}> ({count})</span>
                              </span>
                              {shortfall > 0 ? (
                                <span style={{ fontSize: '10px', fontWeight: 800, color: 'var(--warning-ink)' }}>-{shortfall}</span>
                              ) : extra > 0 ? (
                                <span style={{ fontSize: '10px', fontWeight: 700, color: 'var(--info-ink)' }}>+{extra}</span>
                              ) : null}
                            </div>
                          );
                        })}
                      </div>
                      {showFoundationCourseCodes && (
                        <div style={{
                          marginTop: '7px',
                          padding: '6px 8px',
                          borderRadius: '7px',
                          backgroundColor: 'var(--bg)',
                          border: '1px dashed var(--line)',
                          fontSize: '10.5px',
                          color: 'var(--muted)',
                          display: 'flex',
                          flexDirection: 'column',
                          gap: '3px'
                        }}>
                          {(selectedStudentAudit.foundationCategories || []).map((fc) => (
                            <div key={`${fc.code}_codes`} style={{ lineHeight: 1.35 }}>
                              <strong style={{ color: 'var(--ink)' }}>{fc.code} ({fc.courses?.length || 0}):</strong>{' '}
                              {fc.courses?.length
                                ? fc.courses
                                    .map((c) => `${c.courseCode || c.courseName}${c.semester > 0 ? ` [S${c.semester}]` : ''}`)
                                    .join(', ')
                                : 'None'}
                            </div>
                          ))}
                        </div>
                      )}
                      {(selectedStudentAudit.mandatoryStatus || []).map((ms) => (
                        <div key={ms.id} style={{ marginTop: '6px', fontWeight: 700, color: ms.exempt || ms.met ? '#059669' : '#b45309' }}>
                          {ms.name} ({ms.allowedCategories?.length ? ms.allowedCategories.join('/') : 'Any'}):{' '}
                          {ms.exempt
                            ? `Exempt by ${selectedStudentAudit.programmeTag} config ✓`
                            : ms.met
                              ? `Completed ✓${ms.matchedCourses?.length ? ` (${ms.matchedCourses.map((k) => k.courseCode).filter(Boolean).join(', ')})` : ''}`
                              : `Not Detected (${ms.matchedCount}/${ms.minCourses})`}
                        </div>
                      ))}
                    </div>

                    <div style={{ backgroundColor: 'var(--panel)', border: '1px solid var(--line)', borderRadius: '10px', padding: '10px 12px' }}>
                      <div style={{ fontWeight: 800, marginBottom: '6px', color: 'var(--ink)' }}>
                        Internship &amp; Credit Caps
                      </div>
                      <div style={{ color: selectedStudentRules.INTERNSHIP_REQUIRED === false || (selectedStudentAudit.internshipCredits >= selectedStudentRules.INTERNSHIP_CREDITS && (!selectedStudentAudit.internshipDeadlineStrict || selectedStudentAudit.internshipCompletedBySem5)) ? '#059669' : '#b45309', fontWeight: 700 }}>
                        Internship ({selectedStudentRules.INTERNSHIP_CREDITS} cr / {selectedStudentRules.INTERNSHIP_MAX_MARKS} marks · {(selectedStudentAudit.internshipDueBySemester ?? 5) > 0 ? `by Sem ${selectedStudentAudit.internshipDueBySemester ?? 5}` : 'any semester'}):{' '}
                        {selectedStudentRules.INTERNSHIP_REQUIRED === false
                          ? `Exempt by ${selectedStudentAudit.programmeTag} config ✓`
                          : selectedStudentAudit.internshipCredits >= selectedStudentRules.INTERNSHIP_CREDITS
                            ? selectedStudentAudit.internshipDeadlineStrict && !selectedStudentAudit.internshipCompletedBySem5
                              ? `Late (after Sem ${selectedStudentAudit.internshipDueBySemester})`
                              : `Completed (${selectedStudentAudit.internshipCredits} cr) ✓`
                            : `Pending (${selectedStudentAudit.internshipCredits}/${selectedStudentRules.INTERNSHIP_CREDITS} cr)`}
                      </div>
                      {Array.isArray(selectedStudentAudit.internshipCourses) && selectedStudentAudit.internshipCourses.length > 0 && (
                        <div style={{ marginTop: '3px', fontSize: '10.5px', color: 'var(--muted)', display: 'flex', flexDirection: 'column', gap: '2px' }}>
                          {selectedStudentAudit.internshipCourses.map((ic, idx) => (
                            <div key={`${ic.courseCode || 'int'}_${idx}`}>
                              <strong style={{ color: 'var(--ink)' }}>{ic.courseCode || 'Internship'}</strong>
                              {ic.semester > 0 ? ` · Sem ${ic.semester}` : ''}
                              {ic.semester > 0 && (selectedStudentAudit.internshipDueBySemester ?? 5) > 0 && (
                                <span style={{ color: ic.onTime ? '#059669' : '#b45309', fontWeight: 700 }}>
                                  {ic.onTime ? ' · On time ✓' : ` · Past Sem ${selectedStudentAudit.internshipDueBySemester} due`}
                                </span>
                              )}
                              {ic.hasMarks ? ` · ${ic.obtainedMarks}/${ic.maxMarks} marks` : ''}
                            </div>
                          ))}
                        </div>
                      )}
                      <div style={{ marginTop: '7px', color: 'var(--muted)' }}>
                        Sem 1–6: <strong style={{ color: 'var(--ink)' }}>{selectedStudentAudit.sem1to6Credits} cr</strong> (Min {selectedStudentRules.EXIT_3YR_MIN_CREDITS} · Max {selectedStudentRules.EXIT_3YR_MAX_CREDITS})
                        <div style={{ fontSize: '10.5px', marginTop: '2px' }}>
                          Required: <strong>{selectedStudentAudit.sem1to6EffectiveRequiredCredits ?? selectedStudentAudit.sem1to6Credits}/{selectedStudentRules.EXIT_3YR_MIN_CREDITS} cr</strong>
                          {(selectedStudentAudit.sem1to6ExtraCredits ?? 0) > 0 && (
                            <> · <span style={{ color: 'var(--info-ink)', fontWeight: 700 }}>+{selectedStudentAudit.sem1to6ExtraCredits} extra cr</span></>
                          )}
                          {' · '}
                          {selectedStudentAudit.exit3Yr.exceedsMax ? (
                            <span style={{ color: '#dc2626', fontWeight: 700 }}>Exceeds max cap!</span>
                          ) : (
                            <span>{selectedStudentAudit.sem1to6HeadroomCredits ?? 0} cr headroom</span>
                          )}
                        </div>
                      </div>
                      {selectedStudentRules.ENABLE_4YR_EXIT !== false && (
                        <div style={{ marginTop: '5px', color: 'var(--muted)' }}>
                          Sem 7–8: <strong style={{ color: 'var(--ink)' }}>{selectedStudentAudit.sem7to8Credits} cr</strong> (Min {selectedStudentRules.EXIT_4YR_SEM78_CREDITS} · Total Min {selectedStudentRules.EXIT_4YR_MIN_CREDITS} · Max {selectedStudentRules.EXIT_4YR_MAX_CREDITS})
                          <div style={{ fontSize: '10.5px', marginTop: '2px' }}>
                            {selectedStudentAudit.exit4Yr.exceedsMax ? (
                              <span style={{ color: '#dc2626', fontWeight: 700 }}>Exceeds 4-Yr max cap!</span>
                            ) : (
                              <span>{selectedStudentAudit.sem1to8HeadroomCredits ?? 0} cr headroom under {selectedStudentRules.EXIT_4YR_MAX_CREDITS} cap</span>
                            )}
                            {(selectedStudentAudit.sem7to8Credits > 0 || (selectedStudentAudit.honoursProjectCredits ?? 0) > 0) && (
                              <> · Project: <strong>{selectedStudentAudit.honoursProjectCredits ?? 0}/{selectedStudentRules.HONOURS_PROJECT_MIN_CREDITS ?? 12} cr</strong></>
                            )}
                          </div>
                        </div>
                      )}
                      <div style={{ marginTop: '6px', paddingTop: '5px', borderTop: '1px dashed var(--line)', fontSize: '10.5px', color: 'var(--muted)', display: 'flex', flexDirection: 'column', gap: '2px' }}>
                        <div>
                          Max Duration: <strong>{selectedStudentRules.MAX_YEARS_DURATION} yrs</strong>
                          {selectedStudentAudit.maxCompletionYear ? ` (Limit ${selectedStudentAudit.maxCompletionYear})` : ''}
                          {' · '}Fast-Track (N−1): <strong>3-Yr {selectedStudentRules.FAST_TRACK_3YR_SEMESTERS ?? 5}s</strong>{selectedStudentAudit.exit3Yr.fastTrackEligible ? ' ✓' : ''}
                          {selectedStudentRules.ENABLE_4YR_EXIT !== false && (
                            <> / <strong>4-Yr {selectedStudentRules.FAST_TRACK_4YR_SEMESTERS ?? selectedStudentRules.FAST_TRACK_SEMESTERS ?? 7}s</strong>{selectedStudentAudit.exit4Yr.fastTrackEligible ? ' ✓' : ''}</>
                          )}
                        </div>
                        <div>
                          Slow-Pace (N+2, Cl. 7.5): <strong>3-Yr max {selectedStudentRules.SLOW_PACE_3YR_MAX_SEMESTERS ?? 8} Sem</strong>
                          {selectedStudentRules.ENABLE_4YR_EXIT !== false && (
                            <> / <strong>4-Yr max {selectedStudentRules.SLOW_PACE_4YR_MAX_SEMESTERS ?? 10} Sem</strong></>
                          )}
                          {(selectedStudentAudit.exit3Yr.slowPaceMode || selectedStudentAudit.exit4Yr.slowPaceMode) && (
                            <span style={{ color: 'var(--info-ink)', fontWeight: 700 }}> · Active</span>
                          )}
                        </div>
                      </div>
                      {Array.isArray(selectedStudentAudit.underloadedSemesters) && selectedStudentAudit.underloadedSemesters.length > 0 && (
                        <div style={{ marginTop: '4px', fontSize: '10px', color: 'var(--warning-ink)', fontWeight: 600 }}>
                          Slow-pace / underload (&lt;{selectedStudentRules.MIN_SEMESTER_CREDITS ?? 16} cr floor):{' '}
                          {selectedStudentAudit.underloadedSemesters.map((u) => `S${u.semester} (${u.credits} cr)`).join(', ')}
                        </div>
                      )}
                      {selectedStudentAudit.overloadedSemesters.length > 0 && (
                        <div style={{ marginTop: '4px', fontSize: '10px', color: 'var(--warning-ink)', fontWeight: 600 }}>
                          Over the {selectedStudentAudit.overloadedSemesters[0].maxAllowed} cr semester limit:{' '}
                          {selectedStudentAudit.overloadedSemesters.map((u) => `S${u.semester} (${u.credits} cr)`).join(', ')}. Credits are still counted.
                        </div>
                      )}
                      <div style={{ marginTop: '4px', fontSize: '10px', color: 'var(--muted)' }}>
                        Failed and absent papers earn no credits. The best result counts when a paper is repeated.
                        {(selectedStudentAudit.absentOrFailedCount ?? 0) > 0 && (
                          <div style={{ color: 'var(--warning-ink)', fontWeight: 700 }}>
                            ⚠ {selectedStudentAudit.absentOrFailedCount} paper(s) not passed ({selectedStudentAudit.notPassedCredits} cr not counted)
                          </div>
                        )}
                        {selectedStudentAudit.pendingCourses.length > 0 && (
                          <div style={{ color: 'var(--info-ink)', fontWeight: 700 }}>
                            {selectedStudentAudit.pendingCourses.length} paper(s) without a complete result ({selectedStudentAudit.pendingCredits} cr counted provisionally)
                          </div>
                        )}
                        {Object.keys(selectedStudentAudit.sgpaBySemester).length > 0 && (
                          <div>
                            SGPA: {Object.entries(selectedStudentAudit.sgpaBySemester).map(([sem, v]) => (sem === '0' ? `Semester unknown ${v}` : `S${sem} ${v}`)).join(' · ')}
                            {selectedStudentAudit.overallCgpa !== null ? ` · CGPA so far ${selectedStudentAudit.overallCgpa}` : ''}
                          </div>
                        )}
                      </div>
                    </div>

                    <div style={{ backgroundColor: 'var(--panel)', border: '1px solid var(--line)', borderRadius: '10px', padding: '10px 12px' }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '7px', gap: '6px' }}>
                        <span style={{ fontWeight: 800, color: 'var(--ink)' }}>
                          Discipline Pathway ({selectedStudentAudit.totalDisciplineCredits} / {selectedStudentRules.DISCIPLINE_3YR_MIN_CREDITS} cr)
                        </span>
                        <span style={{ fontSize: '10.5px', fontWeight: 700, color: 'var(--muted)' }}>
                          {Math.max(0, selectedStudentRules.DISCIPLINE_3YR_MIN_CREDITS - selectedStudentAudit.totalDisciplineCredits) === 0
                            ? `${selectedStudentRules.DISCIPLINE_3YR_MIN_CREDITS} cr Met ✓`
                            : `${selectedStudentRules.DISCIPLINE_3YR_MIN_CREDITS - selectedStudentAudit.totalDisciplineCredits} cr to ${selectedStudentRules.DISCIPLINE_3YR_MIN_CREDITS}`}
                        </span>
                      </div>
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                        {Object.entries(selectedStudentAudit.pathways).filter(([, pw]) => pw.enabled !== false).map(([pwKey, pw]) => {
                          const isCurrent = selectedStudentAudit.currentPathwayKey === pwKey;
                          const planObj = selectedStudentAudit.exitPlanner?.pathwayPlans?.find((p) => p.key === pwKey);
                          const discShort = planObj ? planObj.disciplineNeededCredits : 0;
                          return (
                            <div
                              key={pwKey}
                              style={{
                                padding: '6px 8px',
                                borderRadius: '7px',
                                border: pw.met
                                  ? '1px solid rgba(5, 150, 105, 0.35)'
                                  : isCurrent
                                    ? '1px solid rgba(79, 70, 229, 0.35)'
                                    : '1px solid var(--line)',
                                backgroundColor: pw.met
                                  ? 'rgba(16, 185, 129, 0.08)'
                                  : isCurrent
                                    ? 'rgba(79, 70, 229, 0.07)'
                                    : 'var(--bg)'
                              }}
                            >
                              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                                <span style={{
                                  fontWeight: pw.met || isCurrent ? 800 : 600,
                                  color: pw.met ? '#059669' : isCurrent ? '#4338ca' : 'var(--ink)',
                                  fontSize: '11px'
                                }}>
                                  {pw.met ? '✓ ' : isCurrent ? '● ' : '· '}{pw.label}
                                </span>
                                <span style={{
                                  padding: '1px 6px',
                                  borderRadius: '999px',
                                  fontSize: '9.5px',
                                  fontWeight: 800,
                                  backgroundColor: pw.met
                                    ? 'rgba(16, 185, 129, 0.16)'
                                    : isCurrent
                                      ? 'rgba(79, 70, 229, 0.14)'
                                      : 'var(--surface-subtle)',
                                  color: pw.met ? '#059669' : isCurrent ? '#4338ca' : 'var(--muted)'
                                }}>
                                  {pw.met
                                    ? 'Met ✓'
                                    : isCurrent
                                      ? (discShort > 0 ? `Current · +${discShort} cr` : 'Current Track')
                                      : `+${discShort} cr`}
                                </span>
                              </div>
                              <div style={{ fontSize: '10.5px', color: 'var(--muted)', marginTop: '2px', lineHeight: 1.35 }}>
                                {pw.detail}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  </div>

                  {/* 4th-Year Progression Gates (Honours & Honours with Research — Conditionally Rendered) */}
                  {(selectedStudentRules.ENABLE_HONOURS_ENTRY !== false || selectedStudentRules.ENABLE_RESEARCH_ENTRY !== false) && (
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(300px, 1fr))', gap: '10px', fontSize: '11.5px' }}>
                      {selectedStudentRules.ENABLE_HONOURS_ENTRY !== false && (
                        <div style={{
                          backgroundColor: 'var(--panel)',
                          border: `1px solid ${selectedStudentAudit.honoursEntry.eligible ? '#0284c7' : 'var(--line)'}`,
                          borderRadius: '10px',
                          padding: '10px 12px'
                        }}>
                          <div style={{ fontWeight: 800, color: selectedStudentAudit.honoursEntry.eligible ? '#0284c7' : 'var(--ink)', marginBottom: '4px' }}>
                            4th-Year Entry A: UG Honours — {selectedStudentAudit.honoursEntry.eligible ? 'ELIGIBLE' : selectedStudentAudit.honoursEntry.provisional ? 'PROVISIONAL' : 'NOT YET ELIGIBLE'}
                          </div>
                          <div style={{ color: 'var(--muted)', lineHeight: 1.45 }}>
                            <strong>{selectedStudentAudit.honoursEntry.ruleLabel || 'Clause 10.3.1'}:</strong>{' '}
                            {selectedStudentAudit.honoursEntry.clause10_3_1Met
                              ? 'Satisfied ✓'
                              : `Requires all ${selectedStudentRules.EXIT_3YR_MIN_CREDITS} Sem 1–6 credits (${selectedStudentRules.FOUNDATION_TOTAL_CREDITS} Foundation + ${selectedStudentRules.DISCIPLINE_3YR_MIN_CREDITS} Discipline${selectedStudentRules.INTERNSHIP_REQUIRED === false ? '' : ` + ${selectedStudentRules.INTERNSHIP_CREDITS} cr Internship`}).`}
                          </div>
                          {selectedStudentAudit.honoursEntry.doubleMajorRestriction && (
                            <div style={{
                              marginTop: '6px',
                              padding: '6px 8px',
                              borderRadius: '7px',
                              backgroundColor: 'rgba(245, 158, 11, 0.12)',
                              color: 'var(--warning-ink)',
                              fontWeight: 600,
                              lineHeight: 1.4
                            }}>
                              {selectedStudentAudit.honoursEntry.clause14_4Note}
                            </div>
                          )}
                        </div>
                      )}

                      {selectedStudentRules.ENABLE_RESEARCH_ENTRY !== false && (
                        <div style={{
                          backgroundColor: 'var(--panel)',
                          border: `1px solid ${selectedStudentAudit.honoursResearchEntry.eligible ? '#7c3aed' : 'var(--line)'}`,
                          borderRadius: '10px',
                          padding: '10px 12px'
                        }}>
                          <div style={{ fontWeight: 800, color: selectedStudentAudit.honoursResearchEntry.eligible ? '#7c3aed' : 'var(--ink)', marginBottom: '4px' }}>
                            4th-Year Entry B: UG Honours with Research — {selectedStudentAudit.honoursResearchEntry.eligible ? 'ACADEMICALLY ELIGIBLE' : selectedStudentAudit.honoursResearchEntry.provisional ? 'PROVISIONAL' : 'NOT YET ELIGIBLE'}
                          </div>
                          <div style={{ color: 'var(--muted)', lineHeight: 1.45 }}>
                            <div>
                              <strong>{selectedStudentAudit.honoursResearchEntry.ruleLabel || 'Clause 3.10'} (≥ {selectedStudentRules.RESEARCH_MIN_PERCENT}% &amp; CGPA ≥ {selectedStudentRules.RESEARCH_MIN_CGPA}):</strong>{' '}
                              {selectedStudentAudit.estimatedCgpa === null
                                ? 'Marks not available yet'
                                : selectedStudentAudit.honoursResearchEntry.clause3_10Met
                                  ? `${selectedStudentAudit.cgpaProvisional ? 'Met so far' : 'Met'} (${formatScore(selectedStudentAudit)}) ✓`
                                  : `Below threshold (${formatScore(selectedStudentAudit)})`}
                            </div>
                            {selectedStudentAudit.honoursResearchEntry.clause3_9Note && (
                              <div style={{ marginTop: '3px' }}>{selectedStudentAudit.honoursResearchEntry.clause3_9Note}</div>
                            )}
                            {selectedStudentAudit.honoursResearchEntry.clause3_11Note && (
                              <div>{selectedStudentAudit.honoursResearchEntry.clause3_11Note}</div>
                            )}
                          </div>
                        </div>
                      )}
                    </div>
                  )}

                  {/* Deficits List if any */}
                  {selectedStudentAudit.exit3Yr.deficits.length > 0 && (
                    <div style={{
                      padding: '8px 11px',
                      borderRadius: '8px',
                      backgroundColor: 'rgba(245, 158, 11, 0.1)',
                      border: '1px solid rgba(245, 158, 11, 0.28)',
                      fontSize: '11.5px',
                      color: 'var(--warning-ink)'
                    }}>
                      <strong>Remaining for 3-Year UG Exit ({selectedStudentRules.EXIT_3YR_MIN_CREDITS} cr):</strong> {selectedStudentAudit.exit3Yr.deficits.join(' · ')}
                    </div>
                  )}

                  {/* Semester 6 / Exit Course Selection Planner (Subject-Wise Credits Needed per Pathway) */}
                  {selectedStudentAudit.exitPlanner && (
                    <div style={{
                      backgroundColor: 'var(--panel)',
                      border: '1px solid rgba(2, 132, 199, 0.32)',
                      borderRadius: '10px',
                      padding: '12px 14px',
                      display: 'flex',
                      flexDirection: 'column',
                      gap: '10px'
                    }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
                        <div>
                          <div style={{ fontSize: '12.5px', fontWeight: 800, color: 'var(--info-ink)' }}>
                            Next-Semester / Sem 6 Course Selection Planner (Exact Credits Needed per Subject)
                          </div>
                          <div style={{ fontSize: '11px', color: 'var(--muted)', marginTop: '2px' }}>
                            Current pathway first, then the pathways that still fit in the semesters left under the semester credit limit.
                          </div>
                        </div>
                        {selectedStudentAudit.exitPlanner.closestPathway && (
                          <span style={{
                            padding: '3px 10px',
                            borderRadius: '999px',
                            backgroundColor: 'rgba(5, 150, 105, 0.13)',
                            color: 'var(--success-ink)',
                            fontSize: '11px',
                            fontWeight: 800
                          }}>
                            Closest: {selectedStudentAudit.exitPlanner.closestPathway.label} ({selectedStudentAudit.exitPlanner.closestPathway.totalAdditionalCredits} cr needed)
                          </span>
                        )}
                      </div>

                      {/* Multi-Minor Subject Comparison (when student has 2+ secondary disciplines) */}
                      {selectedStudentAudit.exitPlanner.secondaryMinorOptions?.length >= 2 && (
                        <div style={{
                          padding: '8px 10px',
                          borderRadius: '8px',
                          backgroundColor: 'rgba(13, 148, 136, 0.07)',
                          border: '1px solid rgba(13, 148, 136, 0.24)',
                          fontSize: '11.5px'
                        }}>
                          <div style={{ fontWeight: 800, color: 'var(--teal-ink)', marginBottom: '4px' }}>
                            Minor Subject Options ({selectedStudentAudit.exitPlanner.secondaryMinorOptions.length} secondary disciplines detected — choose which to complete in Sem 6):
                          </div>
                          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                            {selectedStudentAudit.exitPlanner.secondaryMinorOptions.map((opt) => (
                              <span
                                key={opt.subjectCode}
                                style={{
                                  padding: '3px 8px',
                                  borderRadius: '6px',
                                  backgroundColor: 'var(--panel)',
                                  border: '1px solid rgba(13, 148, 136, 0.25)',
                                  color: 'var(--ink)',
                                  fontSize: '11px'
                                }}
                              >
                                <strong>{opt.subjectLabel}</strong> ({opt.currentCredits} cr):{' '}
                                {opt.neededForMulti12 === 0 ? `${selectedStudentRules.MULTI_DISC_EACH_MINOR_CREDITS} cr ✓` : `+${opt.neededForMulti12} cr (${opt.neededCoursesForMulti12}×${selectedStudentRules.DISCIPLINE_COURSE_CREDITS}cr) for ${selectedStudentRules.MULTI_DISC_EACH_MINOR_CREDITS} cr`} ·{' '}
                                {opt.neededForMinor24 === 0 ? `${selectedStudentRules.MINOR_MIN_CREDITS} cr ✓` : `+${opt.neededForMinor24} cr (${opt.neededCoursesForMinor24}×${selectedStudentRules.DISCIPLINE_COURSE_CREDITS}cr) for ${selectedStudentRules.MINOR_MIN_CREDITS} cr`}
                              </span>
                            ))}
                          </div>
                        </div>
                      )}

                      {/* All 5 Pathway Subject-Wise Plans */}
                      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(290px, 1fr))', gap: '8px' }}>
                        {selectedStudentAudit.exitPlanner.pathwayPlans.map((plan) => (
                          <div
                            key={plan.key}
                            style={{
                              padding: '9px 11px',
                              borderRadius: '9px',
                              backgroundColor: plan.isClosest ? 'rgba(2, 132, 199, 0.06)' : 'var(--bg)',
                              border: plan.isClosest ? '1.5px solid #0284c7' : '1px solid var(--line)',
                              fontSize: '11.5px',
                              display: 'flex',
                              flexDirection: 'column',
                              gap: '5px'
                            }}
                          >
                            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px' }}>
                              <strong style={{ color: plan.isClosest ? '#0369a1' : 'var(--ink)' }}>
                                {plan.isClosest ? '★ ' : ''}{plan.label}
                              </strong>
                              <span style={{
                                padding: '1px 7px',
                                borderRadius: '999px',
                                fontSize: '10px',
                                fontWeight: 800,
                                backgroundColor: plan.met && selectedStudentAudit.exitPlanner.foundationNeededTotal === 0 && selectedStudentAudit.exitPlanner.internshipNeededCredits === 0
                                  ? 'rgba(16, 185, 129, 0.14)'
                                  : 'var(--surface-subtle)',
                                color: plan.met && selectedStudentAudit.exitPlanner.foundationNeededTotal === 0 && selectedStudentAudit.exitPlanner.internshipNeededCredits === 0
                                  ? '#059669'
                                  : 'var(--muted)'
                              }}>
                                {plan.totalAdditionalCredits === 0 ? 'Complete ✓' : `+${plan.totalAdditionalCredits} cr total`}
                              </span>
                            </div>

                            <div style={{ display: 'flex', flexDirection: 'column', gap: '3px', color: 'var(--muted)', fontSize: '11px' }}>
                              {plan.semesterLimitNote && (
                                <div style={{ color: plan.fitsSemesterLimit ? 'var(--success-ink)' : 'var(--danger-ink, #b91c1c)', fontWeight: 700 }}>
                                  {plan.semesterLimitNote}
                                </div>
                              )}
                              {plan.subjectNeeds.map((sn, idx) => (
                                <div key={`${plan.key}_${sn.role}_${idx}`}>
                                  <strong>{sn.role}</strong> ({sn.subjectLabel}):{' '}
                                  {sn.neededCredits === 0 ? (
                                    <span style={{ color: '#059669', fontWeight: 700 }}>
                                      Met ({sn.currentCredits}/{sn.targetCredits} cr){sn.extraNote ? ` · ${sn.extraNote}` : ' ✓'}
                                    </span>
                                  ) : (
                                    <span style={{ color: 'var(--warning-ink)', fontWeight: 700 }}>
                                      Need +{sn.neededCredits} cr ({sn.neededCourses}×{selectedStudentRules.DISCIPLINE_COURSE_CREDITS}cr) [{sn.currentCredits}/{sn.targetCredits} cr]{sn.extraNote ? ` · ${sn.extraNote}` : ''}
                                    </span>
                                  )}
                                </div>
                              ))}
                              {selectedStudentAudit.exitPlanner.foundationNeeds.filter((f) => f.neededCredits > 0).map((f) => (
                                <div key={`${plan.key}_${f.key}`} style={{ color: 'var(--info-ink)', fontWeight: 600 }}>
                                  <strong>Gen. Foundation ({f.label}):</strong> Need +{f.neededCredits} cr ({f.neededCourses}×{selectedStudentRules.FOUNDATION_COURSE_CREDITS}cr){f.note ? ` · ${f.note}` : ''}
                                </div>
                              ))}
                              {selectedStudentAudit.exitPlanner.internshipNeededCredits > 0 && (
                                <div style={{ color: 'var(--warning-ink)', fontWeight: 600 }}>
                                  <strong>Internship:</strong> Need +{selectedStudentAudit.exitPlanner.internshipNeededCredits} cr (1 mandatory internship)
                                </div>
                              )}
                            </div>
                          </div>
                        ))}
                      </div>
                    </div>
                  )}
                </div>
              )}

              {selectedStudentTermsAudited.map((term) => (
                <div key={term.programTermName} style={{ border: '1px solid var(--line)', borderRadius: '12px', overflow: 'hidden', marginBottom: '14px' }}>
                  <div style={{
                    padding: '10px 14px',
                    backgroundColor: 'var(--bg)',
                    borderBottom: '1px solid var(--line)',
                    fontWeight: 700,
                    fontSize: '13px',
                    display: 'flex',
                    justifyContent: 'space-between',
                    alignItems: 'center'
                  }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                      <span>{term.programTermName}</span>
                      {term.seatNumbers && term.seatNumbers.length > 0 && (
                        <span style={{
                          padding: '2px 8px',
                          borderRadius: '999px',
                          backgroundColor: 'var(--surface-subtle)',
                          border: '1px solid var(--line)',
                          color: 'var(--muted)',
                          fontSize: '11px',
                          fontWeight: 700
                        }}>
                          Seat: {term.seatNumbers.join(', ')}
                        </span>
                      )}
                    </div>
                    <span style={{ fontSize: '11.5px', color: 'var(--accent-glow, var(--accent))', fontWeight: 800 }}>
                      {term.courses.length} Courses &bull; {term.countedCredits} cr counted
                    </span>
                  </div>
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px', textAlign: 'left' }}>
                      <thead>
                        <tr style={{ backgroundColor: 'var(--surface-subtle, var(--bg))' }}>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Course Code</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Category</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Credits</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Course Name</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Sec</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Bundle</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Method / Type</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Marks</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Max</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Result</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Remark</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>User &amp; Import Info</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>ADEC Name</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)', textAlign: 'right' }}>Del</th>
                        </tr>
                      </thead>
                      <tbody>
                        {term.coursesAudited.flatMap(({ course, cInfo, isRepeat, countedCredits }) => {
                          const discRole = cInfo.isDiscipline ? (selectedStudentAudit?.disciplineRoleByCode?.[cInfo.subjectCode] || '') : '';
                          const catSty = getCourseCategoryStyle(cInfo, discRole);
                          const result = lookupCourseResult(selectedStudentAudit, course);
                          return course.entries.map((en, idx) => (
                            <tr key={`${course.courseKey}_${idx}`}>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)', fontFamily: 'monospace', fontWeight: 700 }}>
                                {en.courseCode}
                              </td>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>
                                <span style={{
                                  display: 'inline-block',
                                  padding: '2px 7px',
                                  borderRadius: '999px',
                                  backgroundColor: catSty.bg,
                                  border: `1px solid ${catSty.border}`,
                                  color: catSty.color,
                                  fontSize: '10.5px',
                                  fontWeight: 800,
                                  whiteSpace: 'nowrap'
                                }}>
                                  {catSty.tag}
                                </span>
                              </td>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)', whiteSpace: 'nowrap' }}>
                                {idx === 0 ? (
                                  <span style={{
                                    display: 'inline-block',
                                    padding: '2px 7px',
                                    borderRadius: '999px',
                                    fontSize: '10.5px',
                                    fontWeight: 800,
                                    backgroundColor: isRepeat ? 'rgba(245, 158, 11, 0.14)' : 'rgba(16, 185, 129, 0.12)',
                                    color: isRepeat ? '#b45309' : '#059669'
                                  }}>
                                    {isRepeat ? 'Repeat · 0 cr' : `${countedCredits} cr`}
                                  </span>
                                ) : (
                                  <span style={{ fontSize: '10.5px', color: 'var(--muted)' }}>—</span>
                                )}
                              </td>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>{en.courseName}</td>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>{en.section || '-'}</td>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>{en.bundleNumber || '-'}</td>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>
                                {[en.teachingLearningMethod, en.assessmentType, en.assessmentMethod].filter(Boolean).join(' / ') || '-'}
                              </td>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)', fontWeight: 700 }}>
                                {en.marks || '-'}
                              </td>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>
                                {[en.amMaxMarks, en.atMaxMarks].filter(Boolean).join(' / ') || '-'}
                              </td>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)', fontWeight: 700, color: RESULT_COLORS[result?.status] }}>
                                {idx === 0 && result ? formatCourseResult(result) : <span style={{ color: 'var(--muted)' }}>—</span>}
                              </td>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>{en.remark || '-'}</td>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)', fontSize: '11px', color: 'var(--muted)' }}>
                                {[en.userName, en.userType, en.importType, en.importedOn].filter(Boolean).join(' · ') || '-'}
                              </td>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)', fontSize: '11px' }}>
                                {en.adecName || '-'}
                              </td>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)', textAlign: 'right' }}>
                                <button
                                  type="button"
                                  onClick={() =>
                                    applyBulkDeleteSignatures(
                                      [en.entrySignature],
                                      `Deleted entry "${en.courseCode}" for ${selectedStudent.prn || selectedStudent.seatNumber}.`
                                    )
                                  }
                                  style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#dc2626', padding: '3px' }}
                                  title="Delete this entry from Local Vault"
                                >
                                  <Trash2 size={13} />
                                </button>
                              </td>
                              </tr>
                            ));
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
              ))}
            </div>

            <div style={{
              padding: '12px 20px',
              borderTop: '1px solid var(--line)',
              backgroundColor: 'var(--surface-subtle, var(--bg))',
              display: 'flex',
              justifyContent: 'space-between',
              gap: '8px',
              flexWrap: 'wrap',
              flexShrink: 0
            }}>
              <button
                type="button"
                style={styles.dangerBtn}
                onClick={() => {
                  const studentSigs = selectedStudent.courses.flatMap((c) => c.entries.map((en) => en.entrySignature));
                  setSelectedStudentKey(null);
                  applyBulkDeleteSignatures(studentSigs, `Deleted student ${selectedStudent.prn || selectedStudent.seatNumber}.`);
                }}
              >
                <Trash2 size={14} /> Delete Entire Student from Local Vault
              </button>

              <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
                <button
                  type="button"
                  disabled={Boolean(isExporting)}
                  style={{ ...styles.btn, borderColor: 'var(--accent)', color: 'var(--info-ink)' }}
                  onClick={() => handleDownloadFyugpReport(
                    'single_student',
                    `Student FYUGP Audit — ${selectedStudent.prn || selectedStudent.seatNumber}`,
                    `Student_${selectedStudent.prn || selectedStudent.seatNumber}_Audit`,
                    [selectedStudent]
                  )}
                >
                  <FileSpreadsheet size={14} /> Audit Summary (.xlsx)
                </button>
                <button
                  type="button"
                  disabled={Boolean(isExporting)}
                  style={styles.btn}
                  onClick={() => {
                    const singleEntries = selectedStudent.courses.flatMap((c) => c.entries);
                    handleExportWorkbook(
                      [selectedStudent],
                      singleEntries,
                      `Student_${selectedStudent.prn || selectedStudent.seatNumber}_Courses`
                    );
                  }}
                >
                  <Download size={14} /> {isExporting === 'workbook' ? 'Exporting...' : 'Export This Student (.xlsx)'}
                </button>
                <button type="button" style={styles.primaryBtn} onClick={() => setSelectedStudentKey(null)}>
                  Close
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Manage & Bulk Delete Programme Terms Modal */}
      {termsModalOpen && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(7, 12, 20, 0.68)',
            backdropFilter: 'blur(4px)',
            zIndex: 3500,
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            padding: '16px'
          }}
          onClick={() => setTermsModalOpen(false)}
        >
          <div
            style={{
              backgroundColor: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '16px',
              width: '920px',
              maxWidth: '96vw',
              maxHeight: '90vh',
              display: 'flex',
              flexDirection: 'column',
              overflow: 'hidden',
              boxShadow: '0 24px 60px rgba(0,0,0,0.35)'
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <div style={{
              padding: '15px 20px',
              borderBottom: '1px solid var(--line)',
              backgroundColor: 'var(--surface-subtle, var(--bg))',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              gap: '12px',
              flexShrink: 0
            }}>
              <div>
                <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 800 }}>
                  Saved Programme Terms ({termStats.length})
                </h3>
                <p style={{ margin: '2px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                  Every distinct Programme Term uploaded so far. Filter students by any programme or select multiple terms to bulk-delete.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setTermsModalOpen(false)}
                style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '4px' }}
              >
                <X size={19} />
              </button>
            </div>

            <div style={{ padding: '12px 20px', borderBottom: '1px solid var(--line)', display: 'flex', gap: '10px', flexWrap: 'wrap', alignItems: 'center' }}>
              <div style={{ position: 'relative', flex: '1 1 240px' }}>
                <Search size={14} style={{ position: 'absolute', left: '10px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                <input
                  type="text"
                  value={termModalSearch}
                  onChange={(e) => setTermModalSearch(e.target.value)}
                  placeholder="Search programme or semester..."
                  style={{ ...styles.input, width: '100%', paddingLeft: '32px' }}
                />
              </div>

              {selectedTermsForDelete.length > 0 && (
                <button type="button" style={styles.dangerBtn} onClick={handleBulkRemoveSelectedTerms}>
                  <Trash2 size={13} /> Bulk Delete {selectedTermsForDelete.length} Selected Term(s)
                </button>
              )}
            </div>

            <div style={{ padding: '14px 20px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '8px', flex: 1 }}>
              {termStats
                .filter((t) => {
                  const q = termModalSearch.trim().toLowerCase();
                  if (!q) return true;
                  return t.name.toLowerCase().includes(q) || t.shortLabel.toLowerCase().includes(q);
                })
                .map((t) => {
                  const checked = selectedTermsForDelete.includes(t.name);
                  const isConfirming = confirmDeleteTerm === t.name;
                  return (
                    <div
                      key={t.name}
                      style={{
                        border: `1px solid ${checked ? 'var(--accent)' : 'var(--line)'}`,
                        backgroundColor: checked ? 'var(--accent-soft)' : 'var(--bg)',
                        borderRadius: '10px',
                        padding: '10px 12px',
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center',
                        gap: '12px',
                        flexWrap: 'wrap'
                      }}
                    >
                      <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flex: '1 1 340px' }}>
                        <button
                          type="button"
                          onClick={() =>
                            setSelectedTermsForDelete((prev) =>
                              prev.includes(t.name) ? prev.filter((x) => x !== t.name) : [...prev, t.name]
                            )
                          }
                          style={{ background: 'none', border: 'none', padding: 0, cursor: 'pointer', display: 'flex', color: checked ? 'var(--accent)' : 'var(--muted)' }}
                        >
                          {checked ? <CheckSquare size={17} /> : <Square size={17} />}
                        </button>
                        <div>
                          <div style={{ fontSize: '13px', fontWeight: 700, color: 'var(--ink)' }}>
                            {t.programmeShort}{' '}
                            <span style={{
                              marginLeft: '6px',
                              padding: '2px 7px',
                              borderRadius: '999px',
                              fontSize: '10.5px',
                              backgroundColor: 'var(--accent-soft)',
                              color: 'var(--accent-glow, var(--accent))'
                            }}>
                              {t.badge}
                            </span>
                          </div>
                          <div style={{ fontSize: '11px', color: 'var(--muted)', marginTop: '2px' }}>
                            {t.name} &bull; <strong>{t.count.toLocaleString()}</strong> entries
                          </div>
                        </div>
                      </div>

                      <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                        <button
                          type="button"
                          style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }}
                          onClick={() => {
                            setFilterTerm(t.name);
                            setFilterSemester('ALL');
                            setPage(1);
                            setTermsModalOpen(false);
                          }}
                        >
                          Filter View
                        </button>
                        {isConfirming ? (
                          <>
                            <button
                              type="button"
                              style={{ ...styles.dangerBtn, padding: '5px 10px', fontSize: '11.5px' }}
                              onClick={() => handleRemoveTerm(t.name)}
                            >
                              Confirm Delete
                            </button>
                            <button
                              type="button"
                              style={{ ...styles.btn, padding: '5px 9px', fontSize: '11.5px' }}
                              onClick={() => setConfirmDeleteTerm(null)}
                            >
                              Cancel
                            </button>
                          </>
                        ) : (
                          <button
                            type="button"
                            style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px', color: '#dc2626' }}
                            onClick={() => setConfirmDeleteTerm(t.name)}
                          >
                            <Trash2 size={12} /> Delete
                          </button>
                        )}
                      </div>
                    </div>
                  );
                })}
            </div>

            <div style={{
              padding: '12px 20px',
              borderTop: '1px solid var(--line)',
              backgroundColor: 'var(--surface-subtle, var(--bg))',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center'
            }}>
              <span style={{ fontSize: '12px', color: 'var(--muted)' }}>
                Total Entries Saved: <strong>{rawEntries.length.toLocaleString()}</strong>
              </span>
              <button type="button" style={styles.primaryBtn} onClick={() => setTermsModalOpen(false)}>
                Done
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Manage & Bulk Delete Uploaded Sheets Modal */}
      {sheetsModalOpen && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(7, 12, 20, 0.68)',
            backdropFilter: 'blur(4px)',
            zIndex: 3500,
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            padding: '16px'
          }}
          onClick={() => setSheetsModalOpen(false)}
        >
          <div
            style={{
              backgroundColor: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '16px',
              width: '920px',
              maxWidth: '96vw',
              maxHeight: '90vh',
              display: 'flex',
              flexDirection: 'column',
              overflow: 'hidden',
              boxShadow: '0 24px 60px rgba(0,0,0,0.35)'
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <div style={{
              padding: '15px 20px',
              borderBottom: '1px solid var(--line)',
              backgroundColor: 'var(--surface-subtle, var(--bg))',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              gap: '12px',
              flexShrink: 0
            }}>
              <div>
                <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 800 }}>
                  Saved Uploaded Sheets / Files in Local Vault ({sourceFileStats.length})
                </h3>
                <p style={{ margin: '2px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                  View every uploaded Excel/CSV/ZIP sheet saved locally, filter by sheet, or select multiple sheets for bulk deletion.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setSheetsModalOpen(false)}
                style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '4px' }}
              >
                <X size={19} />
              </button>
            </div>

            <div style={{ padding: '12px 20px', borderBottom: '1px solid var(--line)', display: 'flex', gap: '10px', flexWrap: 'wrap', alignItems: 'center' }}>
              <div style={{ position: 'relative', flex: '1 1 220px' }}>
                <Search size={14} style={{ position: 'absolute', left: '10px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                <input
                  type="text"
                  value={sheetModalSearch}
                  onChange={(e) => setSheetModalSearch(e.target.value)}
                  placeholder="Search sheet name, semester, or stream..."
                  style={{ ...styles.input, width: '100%', paddingLeft: '32px' }}
                />
              </div>

              <select
                value={sheetSortBy}
                onChange={(e) => setSheetSortBy(e.target.value)}
                aria-label="Sort sheets in manager modal"
                style={{ ...styles.input, padding: '7px 9px', fontSize: '12px' }}
              >
                <option value="upload_asc">Order: Upload (#1 → #N)</option>
                <option value="upload_desc">Latest Uploaded First</option>
                <option value="semester">Semester Order</option>
                <option value="rows_desc">Most Rows First</option>
              </select>

              <button
                type="button"
                style={styles.btn}
                onClick={() => {
                  const q = sheetModalSearch.trim().toLowerCase();
                  const visibleNames = sourceFileStats
                    .filter((s) =>
                      !q ||
                      s.name.toLowerCase().includes(q) ||
                      s.semesters.some((sem) => sem.badge.toLowerCase().includes(q)) ||
                      s.streams.some((st) => st.tag.toLowerCase().includes(q))
                    )
                    .map((s) => s.name);
                  const allSelected = visibleNames.length > 0 && visibleNames.every((n) => selectedSheetsForDelete.includes(n));
                  setSelectedSheetsForDelete(
                    allSelected
                      ? selectedSheetsForDelete.filter((n) => !visibleNames.includes(n))
                      : Array.from(new Set([...selectedSheetsForDelete, ...visibleNames]))
                  );
                }}
              >
                Select Visible
              </button>

              {selectedSheetsForDelete.length > 0 && (
                <button
                  type="button"
                  style={styles.dangerBtn}
                  onClick={async () => {
                    const chosen = [...selectedSheetsForDelete];
                    setSheetsModalOpen(false);
                    await applyBulkDeleteBySourceFiles(chosen);
                  }}
                >
                  <Trash2 size={13} /> Bulk Delete {selectedSheetsForDelete.length} Sheet(s)
                </button>
              )}
            </div>

            <div style={{ padding: '14px 20px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '8px', flex: 1 }}>
              {sortSheetList(
                sourceFileStats.filter((sf) => {
                  const q = sheetModalSearch.trim().toLowerCase();
                  if (!q) return true;
                  return (
                    sf.name.toLowerCase().includes(q) ||
                    sf.termsSample.some((t) => t.toLowerCase().includes(q)) ||
                    sf.semesters.some((sem) => sem.badge.toLowerCase().includes(q)) ||
                    sf.streams.some((st) => st.tag.toLowerCase().includes(q))
                  );
                })
              ).map((sf) => {
                  const checked = selectedSheetsForDelete.includes(sf.name);
                  const isConfirming = confirmDeleteSheet === sf.name;
                  return (
                    <div
                      key={sf.name}
                      style={{
                        border: `1px solid ${checked ? 'var(--accent)' : 'var(--line)'}`,
                        backgroundColor: checked ? 'var(--accent-soft)' : 'var(--bg)',
                        borderRadius: '10px',
                        padding: '10px 12px',
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center',
                        gap: '12px',
                        flexWrap: 'wrap'
                      }}
                    >
                      <div style={{ display: 'flex', alignItems: 'flex-start', gap: '10px', flex: '1 1 360px' }}>
                        <button
                          type="button"
                          onClick={() =>
                            setSelectedSheetsForDelete((prev) =>
                              prev.includes(sf.name) ? prev.filter((x) => x !== sf.name) : [...prev, sf.name]
                            )
                          }
                          style={{ background: 'none', border: 'none', padding: 0, cursor: 'pointer', display: 'flex', color: checked ? 'var(--accent)' : 'var(--muted)', marginTop: '3px' }}
                        >
                          {checked ? <CheckSquare size={17} /> : <Square size={17} />}
                        </button>
                        <div style={{ minWidth: 0 }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                            <span style={{
                              display: 'inline-block',
                              padding: '1px 6px',
                              borderRadius: '6px',
                              backgroundColor: 'var(--panel)',
                              border: '1px solid var(--line)',
                              fontSize: '10.5px',
                              fontWeight: 700,
                              color: 'var(--muted)'
                            }}>
                              #{sf.uploadOrder}
                            </span>
                            <span style={{ fontSize: '13px', fontWeight: 700, color: 'var(--ink)', wordBreak: 'break-word' }}>
                              {sf.name}
                            </span>
                          </div>
                          <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '3px' }}>
                            <strong>{sf.studentCount.toLocaleString()}</strong> students &bull;{' '}
                            <strong>{sf.count.toLocaleString()}</strong> course rows &bull;{' '}
                            <strong>{sf.termCount}</strong> programme term(s) &bull;{' '}
                            <strong>{sf.uploadDateLabel}</strong>
                            {sf.uploadDateSource ? ` (${sf.uploadDateSource})` : ''}
                          </div>
                          <div style={{ display: 'flex', gap: '5px', flexWrap: 'wrap', marginTop: '6px', alignItems: 'center' }}>
                            {sf.streams.map((st) => {
                              const c = getProgrammeTagStyle(st.tag, rulesConfig);
                              return (
                                <span
                                  key={st.tag}
                                  style={{
                                    padding: '2px 7px',
                                    borderRadius: '999px',
                                    fontSize: '10.5px',
                                    fontWeight: 700,
                                    backgroundColor: c.bg,
                                    border: `1px solid ${c.border}`,
                                    color: c.color
                                  }}
                                >
                                  {st.tag} · {st.studentCount.toLocaleString()}
                                </span>
                              );
                            })}
                            {sf.semesters.map((sem) => (
                              <span
                                key={sem.badge}
                                style={{
                                  padding: '2px 7px',
                                  borderRadius: '6px',
                                  fontSize: '10.5px',
                                  fontWeight: 600,
                                  backgroundColor: 'var(--panel)',
                                  border: '1px solid var(--line)',
                                  color: 'var(--ink)'
                                }}
                              >
                                {sem.badge}
                              </span>
                            ))}
                          </div>
                        </div>
                      </div>

                      <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                        <button
                          type="button"
                          style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }}
                          onClick={() => {
                            setFilterSourceFile(sf.name);
                            setPage(1);
                            setSheetsModalOpen(false);
                          }}
                        >
                          Filter View
                        </button>
                        {isConfirming ? (
                          <>
                            <button
                              type="button"
                              style={{ ...styles.dangerBtn, padding: '5px 10px', fontSize: '11.5px' }}
                              onClick={() => applyBulkDeleteBySourceFiles([sf.name])}
                            >
                              Confirm Delete
                            </button>
                            <button
                              type="button"
                              style={{ ...styles.btn, padding: '5px 9px', fontSize: '11.5px' }}
                              onClick={() => setConfirmDeleteSheet(null)}
                            >
                              Cancel
                            </button>
                          </>
                        ) : (
                          <button
                            type="button"
                            style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px', color: '#dc2626' }}
                            onClick={() => setConfirmDeleteSheet(sf.name)}
                          >
                            <Trash2 size={12} /> Delete Sheet
                          </button>
                        )}
                      </div>
                    </div>
                  );
                })}
            </div>

            <div style={{
              padding: '12px 20px',
              borderTop: '1px solid var(--line)',
              backgroundColor: 'var(--surface-subtle, var(--bg))',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center'
            }}>
              <span style={{ fontSize: '12px', color: 'var(--muted)' }}>
                Total Saved Entries Across All Sheets: <strong>{rawEntries.length.toLocaleString()}</strong>
              </span>
              <button type="button" style={styles.primaryBtn} onClick={() => setSheetsModalOpen(false)}>
                Done
              </button>
            </div>
          </div>
        </div>
      )}
      {/* Targeted FYUGP Reports & Instant Excel Exports Modal */}
      {reportsModalOpen && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(7, 12, 20, 0.68)',
            backdropFilter: 'blur(4px)',
            zIndex: 3500,
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            padding: '16px'
          }}
          onClick={() => setReportsModalOpen(false)}
        >
          <div
            style={{
              backgroundColor: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '16px',
              width: '860px',
              maxWidth: '96vw',
              maxHeight: '88vh',
              display: 'flex',
              flexDirection: 'column',
              overflow: 'hidden',
              boxShadow: '0 24px 60px rgba(0,0,0,0.35)'
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <div style={{
              padding: '15px 20px',
              borderBottom: '1px solid var(--line)',
              backgroundColor: 'var(--surface-subtle, var(--bg))',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              gap: '12px',
              flexShrink: 0
            }}>
              <div>
                <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 800 }}>
                  FYUGP Targeted Reports &amp; Instant Excel Exports
                </h3>
                <p style={{ margin: '2px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                  Each download produces a fast 2-sheet Excel report (<code>Report_Summary</code> + <code>Students_Audit_List</code>) ready for review or sharing.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setReportsModalOpen(false)}
                style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '4px' }}
              >
                <X size={19} />
              </button>
            </div>

            <div style={{ padding: '16px 20px', overflowY: 'auto', flex: 1, minHeight: 0 }}>
              <div style={{ marginBottom: '14px', position: 'relative' }}>
                <Search size={14} style={{ position: 'absolute', left: '11px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)', pointerEvents: 'none' }} />
                <input
                  type="text"
                  value={reportSearch}
                  onChange={(e) => setReportSearch(e.target.value)}
                  placeholder="Search reports (e.g. KKS, college, restriction, double major, slow pace, SLL)..."
                  style={{ ...styles.input, width: '100%', paddingLeft: '32px' }}
                  aria-label="Search FYUGP reports"
                />
              </div>
              {(() => {
                const rq = reportSearch.trim().toLowerCase();
                const reportSections = [
                  {
                    section: 'Compliance, Restrictions & Deficit Reports',
                    accent: 'var(--warning-ink)',
                    items: [
                      { key: 'missing_kks', title: `Students Missing Mandatory Courses (${rulesConfig?.universityName || 'Configured Rules'})`, slug: 'Missing_Mandatory_Course_Students', count: fyugpSummaryStats.missingKks, filterType: 'eligibility' },
                      { key: 'missing_intern', title: `Students Missing Mandatory Internship (${rulesConfig?.baseRules?.INTERNSHIP_CREDITS ?? 2} cr by Sem ${rulesConfig?.courseClassification?.internship?.dueBySemester ?? 5})`, slug: 'Missing_Internship_Students', count: fyugpSummaryStats.missingIntern, filterType: 'eligibility' },
                      { key: 'foundation_deficit', title: `Students with General Foundation Deficit (< ${rulesConfig?.baseRules?.FOUNDATION_TOTAL_CREDITS ?? 39} cr)`, slug: 'Foundation_Deficit_Students', count: fyugpSummaryStats.foundationDeficit, filterType: 'eligibility' },
                      { key: 'absent_or_failed', title: 'Students with Absent / Failed Courses', slug: 'Absent_Or_Failed_Students', count: fyugpSummaryStats.absentOrFailed, filterType: 'eligibility' },
                      { key: 'results_pending', title: 'Students with Papers Without a Complete Result', slug: 'Results_Pending_Students', count: fyugpSummaryStats.resultsPending, filterType: 'eligibility' },
                      { key: 'over_credit_cap', title: 'Students Exceeding Maximum Credit Cap', slug: 'Exceeds_Credit_Cap_Students', count: fyugpSummaryStats.overCreditCap, filterType: 'eligibility' },
                      { key: 'underloaded_sem', title: 'Students with Underloaded Semesters (Below Credit Floor)', slug: 'Underloaded_Semester_Students', count: fyugpSummaryStats.underloadedSem, filterType: 'eligibility' },
                      { key: 'overloaded_sem', title: 'Students Over the Semester Credit Limit', slug: 'Over_Semester_Credit_Limit_Students', count: fyugpSummaryStats.overloadedSem, filterType: 'eligibility' },
                      { key: 'paper_count_mismatch', title: 'Students Not Matching Semester-Wise Paper Counts', slug: 'Semester_Paper_Count_Mismatch_Students', count: fyugpSummaryStats.paperCountMismatch, filterType: 'eligibility' },
                      { key: 'paper_count_exception', title: 'Students Allowed Different Semester Paper Counts (Exceptions)', slug: 'Semester_Paper_Count_Exception_Students', count: fyugpSummaryStats.paperCountException, filterType: 'eligibility' },
                      { key: 'exit3_deficit', title: '3-Year UG Exit Pending / Deficit Students', slug: '3Yr_Exit_Deficit_Students', count: fyugpSummaryStats.exit3Deficit, filterType: 'eligibility' },
                      { key: 'restriction_flagged', title: 'Programme–Paper Restriction Flagged Students (No Permission)', slug: 'Restriction_Flagged_Students', count: fyugpSummaryStats.restrictionFlagged, filterType: 'eligibility' },
                      { key: 'blocks_exit_violation', title: 'Exit-Blocking Restriction Violations (No PRN Permission)', slug: 'Exit_Blocking_Violations', count: fyugpSummaryStats.blocksExitViolation, filterType: 'eligibility' },
                      { key: 'restriction_permitted', title: 'University Permitted Students (PRN Flagged)', slug: 'University_Permitted_PRN_Students', count: fyugpSummaryStats.restrictionPermitted, filterType: 'eligibility' },
                      { key: 'restriction_any', title: 'All Programme–Paper Conflict Students (Flagged + Permitted)', slug: 'All_Programme_Paper_Conflicts', count: fyugpSummaryStats.restrictionAny, filterType: 'eligibility' }
                    ]
                  },
                  {
                    section: 'Degree Pathway & Major / Minor Reports',
                    accent: 'var(--indigo-ink)',
                    items: [
                      { key: 'multidisciplinary', title: `${rulesConfig?.pathwayConfig?.multidisciplinary?.label || 'Multidisciplinary / Interdisciplinary'} Students (${rulesConfig?.baseRules?.MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP ?? 94} cr)`, slug: 'Multidisciplinary_Degree_Students', count: fyugpSummaryStats.multidisciplinary, filterType: 'eligibility' },
                      { key: 'single_major', title: `${rulesConfig?.pathwayConfig?.singleMajor?.label || 'Single Major'} Students (${rulesConfig?.baseRules?.MAJOR_MIN_CREDITS ?? 68} + ${rulesConfig?.baseRules?.SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS ?? 24} cr)`, slug: 'Single_Major_Students', count: fyugpSummaryStats.singleMajor, filterType: 'eligibility' },
                      { key: 'major_with_minor', title: `${rulesConfig?.pathwayConfig?.majorWithMinor?.label || 'Major with Minor'} Students`, slug: 'Major_With_Minor_Students', count: fyugpSummaryStats.majorWithMinor, filterType: 'eligibility' },
                      { key: 'major_vocational_minor', title: `${rulesConfig?.pathwayConfig?.majorWithVocationalMinor?.label || 'Major with Vocational Minor'} Students`, slug: 'Major_With_Vocational_Minor_Students', count: fyugpSummaryStats.majorWithVocationalMinor || 0, filterType: 'eligibility' },
                      { key: 'major_multi_disc', title: `${rulesConfig?.pathwayConfig?.majorWithMultipleDisciplines?.label || 'Major with Multiple Disciplines'} Students (${rulesConfig?.baseRules?.MAJOR_MIN_CREDITS ?? 68} + ${rulesConfig?.baseRules?.MULTI_DISC_EACH_MINOR_CREDITS ?? 12} + ${rulesConfig?.baseRules?.MULTI_DISC_EACH_MINOR_CREDITS ?? 12})`, slug: 'Major_Multiple_Disciplines_Students', count: fyugpSummaryStats.majorMultiDisc, filterType: 'eligibility' },
                      { key: 'double_major', title: `${rulesConfig?.pathwayConfig?.doubleMajor?.label || 'Double Major'} Students (${rulesConfig?.baseRules?.MAJOR_MIN_CREDITS ?? 68} + ${rulesConfig?.baseRules?.DOUBLE_MAJOR_B_MIN_CREDITS ?? 54} cr)`, slug: 'Double_Major_Students', count: fyugpSummaryStats.doubleMajor, filterType: 'eligibility' },
                      { key: 'multi_minor_planner', title: 'Multi-Minor Credit Planner (2+ Minors — Next-Sem Guidance)', slug: 'Multi_Minor_Credit_Planner', count: fyugpSummaryStats.multiMinorPlanner, filterType: 'eligibility' },
                      ...(rulesConfig?.customPathways || []).filter((cp) => cp.enabled !== false).map((cp) => ({
                        key: `custom_pw:${cp.id}`,
                        title: `${cp.label} Students (Custom Pathway)`,
                        slug: `Custom_Pathway_${cp.id}_Students`,
                        count: fyugpSummaryStats.customPathways?.[cp.id] || 0,
                        filterType: 'eligibility'
                      }))
                    ]
                  },
                  {
                    section: 'Exit, Pace & 4th-Year Progression Reports',
                    accent: 'var(--success-ink)',
                    items: [
                      { key: 'exit3_eligible', title: `3-Year UG Degree Exit Eligible (${rulesConfig?.baseRules?.EXIT_3YR_MIN_CREDITS ?? 133} cr)`, slug: '3Yr_Exit_Eligible_Students', count: fyugpSummaryStats.exit3Eligible, filterType: 'eligibility' },
                      { key: 'exit3_provisional', title: '3-Year UG Exit Provisional (Results Awaited)', slug: '3Yr_Exit_Provisional_Students', count: fyugpSummaryStats.exit3Provisional, filterType: 'eligibility' },
                      { key: 'honours_eligible', title: `4-Year UG Honours Entry Eligible (${rulesConfig?.baseRules?.HONOURS_RULE_LABEL || 'Clause 10.3.1'})`, slug: '4Yr_Honours_Eligible_Students', count: fyugpSummaryStats.honoursEligible, filterType: 'eligibility' },
                      { key: 'research_eligible', title: `4-Year UG Honours with Research Eligible (${rulesConfig?.baseRules?.RESEARCH_SCORE_RULE_LABEL || 'Cl. 3.10'} ≥ ${rulesConfig?.baseRules?.RESEARCH_MIN_PERCENT ?? 75}%)`, slug: '4Yr_Honours_Research_Students', count: fyugpSummaryStats.researchEligible, filterType: 'eligibility' },
                      { key: 'exit4_eligible', title: `4-Year UG Degree Exit Eligible (${rulesConfig?.baseRules?.EXIT_4YR_MIN_CREDITS ?? 177} cr)`, slug: '4Yr_Exit_Eligible_Students', count: fyugpSummaryStats.exit4Eligible, filterType: 'eligibility' },
                      { key: 'fast_track', title: 'Fast-Track (N−1 Semesters) Candidates', slug: 'Fast_Track_N1_Students', count: fyugpSummaryStats.fastTrack, filterType: 'eligibility' },
                      { key: 'slow_pace', title: 'Slow-Pace (N+2 Extension) Students', slug: 'Slow_Pace_N2_Students', count: fyugpSummaryStats.slowPace, filterType: 'eligibility' }
                    ]
                  },
                  {
                    section: 'Streams, Analytical Summaries, Transfers & Master Reports',
                    accent: 'var(--info-ink)',
                    items: [
                      { key: 'college_summary', title: 'College-Wise FYUGP Summary (Pass / Exit / Deficit / Restrictions)', slug: 'FYUGP_College_Wise_Summary', count: allStudents.length, filterType: 'none' },
                      { key: 'subject_summary', title: 'Major Subject-Wise Summary (Pathways / Avg Credits / %)', slug: 'FYUGP_Major_Subject_Summary', count: allStudents.length, filterType: 'none' },
                      ...(enabledStreamIds || []).map((sid) => ({
                        key: `stream:${sid}`,
                        title: `Stream Report: ${sid} Students`,
                        slug: `Stream_${sid}_Students`,
                        count: programmeTagCounts[sid] || 0,
                        filterType: 'stream'
                      })),
                      ...(programmeTagCounts.Other > 0
                        ? [{ key: 'stream:Other', title: 'Stream Report: Other / Unmatched Terms', slug: 'Stream_Other_Students', count: programmeTagCounts.Other, filterType: 'stream' }]
                        : []),
                      { key: 'college_transfer', title: 'College Transfer Students (Seat College Code Changed)', slug: 'FYUGP_College_Transfer_Students', count: transferStats.collegeTransfers, filterType: 'transfer' },
                      { key: 'programme_change', title: 'Programme Change Students (Seat Subject Code Changed)', slug: 'FYUGP_Programme_Change_Students', count: transferStats.programmeChanges, filterType: 'transfer' },
                      { key: 'current_filtered', title: 'Current On-Screen Filtered Students (Fast Audit Excel)', slug: 'FYUGP_Filtered_Students_Audit', count: filteredStudents.length, filterType: 'none' },
                      { key: 'all_students', title: 'Complete 4-Sheet Master FYUGP Audit (All Students + College + Major)', slug: 'FYUGP_Complete_Master_Audit', count: allStudents.length, filterType: 'none' }
                    ]
                  }
                ]
                  .map((grp) => ({
                    ...grp,
                    items: rq
                      ? grp.items.filter((it) => it.title.toLowerCase().includes(rq) || grp.section.toLowerCase().includes(rq))
                      : grp.items
                  }))
                  .filter((grp) => grp.items.length > 0);

                if (reportSections.length === 0) {
                  return (
                    <div style={{ padding: '24px', textAlign: 'center', color: 'var(--muted)', fontSize: '12.5px' }}>
                      No reports match "{reportSearch}".
                    </div>
                  );
                }

                return reportSections.map((grp) => (
                  <div key={grp.section} style={{ marginBottom: '16px' }}>
                    <div style={{ fontSize: '12px', fontWeight: 800, textTransform: 'uppercase', letterSpacing: '0.04em', color: grp.accent, marginBottom: '8px' }}>
                      {grp.section}
                    </div>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                      {grp.items.map((item) => (
                        <div
                          key={item.key}
                          style={{
                            display: 'flex',
                            justifyContent: 'space-between',
                            alignItems: 'center',
                            gap: '10px',
                            flexWrap: 'wrap',
                            padding: '9px 12px',
                            borderRadius: '9px',
                            border: '1px solid var(--line)',
                            backgroundColor: 'var(--bg)'
                          }}
                        >
                          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                            <span style={{ fontSize: '12.5px', fontWeight: 700, color: 'var(--ink)' }}>{item.title}</span>
                            <span style={{
                              padding: '2px 8px',
                              borderRadius: '999px',
                              backgroundColor: item.count > 0 ? 'var(--accent-soft)' : 'var(--surface-subtle)',
                              color: item.count > 0 ? 'var(--accent-glow, var(--accent))' : 'var(--muted)',
                              fontSize: '11px',
                              fontWeight: 800
                            }}>
                              {item.count.toLocaleString()} student{item.count === 1 ? '' : 's'}
                            </span>
                          </div>

                          <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                            {item.filterType !== 'none' && (
                              <button
                                type="button"
                                style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }}
                                onClick={() => {
                                  clearAllFilters();
                                  if (item.filterType === 'eligibility') setFilterEligibility(item.key);
                                  else if (item.filterType === 'transfer') setFilterTransfer(item.key);
                                  else if (item.filterType === 'stream') setFilterProgrammeTag(item.key.slice('stream:'.length));
                                  setReportsModalOpen(false);
                                }}
                              >
                                <Eye size={12} /> View
                              </button>
                            )}
                            <button
                              type="button"
                              disabled={item.count === 0 || Boolean(isExporting)}
                              style={{
                                ...styles.primaryBtn,
                                padding: '5px 11px',
                                fontSize: '11.5px',
                                opacity: item.count === 0 || isExporting ? 0.5 : 1,
                                cursor: item.count === 0 || isExporting ? 'not-allowed' : 'pointer'
                              }}
                              onClick={() => handleDownloadFyugpReport(item.key, item.title, item.slug)}
                            >
                              <Download size={12} /> {isExporting === item.key ? 'Exporting...' : 'Excel'}
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                ));
              })()}
            </div>

            <div style={{
              padding: '12px 20px',
              borderTop: '1px solid var(--line)',
              backgroundColor: 'var(--surface-subtle, var(--bg))',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              flexShrink: 0
            }}>
              <span style={{ fontSize: '12px', color: 'var(--muted)' }}>
                Tip: Combine College, Major, Minor, or Stream filters on screen and use <strong>Current On-Screen Filtered Students</strong> for custom slices.
              </span>
              <button type="button" style={styles.btn} onClick={() => setReportsModalOpen(false)}>
                Close
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Encrypted Local PRN University Permissions Modal */}
      {permissionsModalOpen && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(7, 12, 20, 0.7)',
            backdropFilter: 'blur(4px)',
            zIndex: 3800,
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            padding: '16px'
          }}
          onClick={() => setPermissionsModalOpen(false)}
        >
          <div
            style={{
              backgroundColor: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '16px',
              width: '820px',
              maxWidth: '96vw',
              maxHeight: '90vh',
              display: 'flex',
              flexDirection: 'column',
              overflow: 'hidden',
              boxShadow: '0 24px 60px rgba(0,0,0,0.4)'
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <div style={{
              padding: '15px 20px',
              borderBottom: '1px solid var(--line)',
              backgroundColor: 'var(--surface-subtle, var(--bg))',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              gap: '12px'
            }}>
              <div>
                <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 800, display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <ShieldCheck size={18} color="#059669" /> University Permissions (PRN Exemptions)
                </h3>
                <p style={{ margin: '3px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                  Flag PRNs granted special University permission for restricted papers (e.g. English students studying Functional English) or for a different number of papers in a semester. Stored encrypted locally in IndexedDB.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setPermissionsModalOpen(false)}
                style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '4px' }}
              >
                <X size={19} />
              </button>
            </div>

            <div style={{ padding: '16px 20px', overflowY: 'auto', flex: 1, minHeight: 0, display: 'flex', flexDirection: 'column', gap: '14px' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
                <div style={{ display: 'flex', gap: '6px' }}>
                  <button
                    type="button"
                    style={permMode === 'single' ? styles.primaryBtn : styles.btn}
                    onClick={() => setPermMode('single')}
                  >
                    <Plus size={13} /> Single PRN
                  </button>
                  <button
                    type="button"
                    style={permMode === 'bulk' ? styles.primaryBtn : styles.btn}
                    onClick={() => setPermMode('bulk')}
                  >
                    <Layers size={13} /> Bulk Paste PRNs
                  </button>
                </div>

                <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
                  <input
                    ref={permImportInputRef}
                    type="file"
                    accept=".json"
                    style={{ display: 'none' }}
                    onChange={(e) => {
                      const f = e.target.files?.[0];
                      if (f) handleImportPermissionsJson(f);
                      e.target.value = '';
                    }}
                  />
                  <button type="button" style={styles.btn} onClick={() => permImportInputRef.current?.click()}>
                    <UploadCloud size={13} /> Import JSON
                  </button>
                  <button
                    type="button"
                    style={{ ...styles.btn, borderColor: 'var(--accent)', color: 'var(--info-ink)' }}
                    disabled={fyugpSummaryStats.restrictionAny === 0 || Boolean(isExporting)}
                    onClick={() => handleDownloadFyugpReport('restriction_any', 'All Programme–Paper Conflict Students (Flagged + Permitted)', 'All_Programme_Paper_Conflicts')}
                  >
                    <FileSpreadsheet size={13} /> Export Conflicts (.xlsx)
                  </button>
                  <button
                    type="button"
                    style={styles.btn}
                    disabled={prnPermissions.length === 0}
                    onClick={handleExportPermissionsJson}
                  >
                    <Download size={13} /> Export JSON
                  </button>
                </div>
              </div>

              <div style={{ padding: '12px 14px', borderRadius: '11px', border: '1px solid var(--line)', backgroundColor: 'var(--bg)', display: 'flex', flexDirection: 'column', gap: '10px' }}>
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '10px' }}>
                  {permMode === 'single' && (
                    <div>
                      <div style={{ fontSize: '11px', fontWeight: 700, color: 'var(--muted)', marginBottom: '4px' }}>PRN *</div>
                      <input
                        type="text"
                        value={permDraftPrn}
                        onChange={(e) => setPermDraftPrn(e.target.value)}
                        placeholder="e.g. 2024012600012345"
                        style={styles.input}
                      />
                    </div>
                  )}
                  <div style={{ minWidth: 0 }}>
                    <div style={{ fontSize: '11px', fontWeight: 700, color: 'var(--muted)', marginBottom: '4px' }}>Rule to Exempt From</div>
                    <select
                      value={permDraftRuleId}
                      onChange={(e) => setPermDraftRuleId(e.target.value)}
                      style={{ ...styles.input, width: '100%' }}
                    >
                      {(rulesConfig?.courseRestrictionRules || []).map((r) => (
                        <option key={r.id} value={r.id}>{r.name}</option>
                      ))}
                      <option value="*">All Restriction Rules (*)</option>
                      {paperPermissionOptions.map((o) => (
                        <option key={o.id} value={o.id}>{o.label}</option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <div style={{ fontSize: '11px', fontWeight: 700, color: 'var(--muted)', marginBottom: '4px' }}>UO / Order Reference</div>
                    <input
                      type="text"
                      value={permDraftOrderRef}
                      onChange={(e) => setPermDraftOrderRef(e.target.value)}
                      placeholder="e.g. UO No. 1234/2026"
                      style={styles.input}
                    />
                  </div>
                  <div>
                    <div style={{ fontSize: '11px', fontWeight: 700, color: 'var(--muted)', marginBottom: '4px' }}>Remarks / Note</div>
                    <input
                      type="text"
                      value={permDraftNote}
                      onChange={(e) => setPermDraftNote(e.target.value)}
                      placeholder="e.g. Special permission approved"
                      style={styles.input}
                    />
                  </div>
                </div>

                {permMode === 'bulk' ? (
                  <>
                    <textarea
                      rows={4}
                      value={permBulkText}
                      onChange={(e) => setPermBulkText(e.target.value)}
                      placeholder={'Paste one PRN per line (or PRN, UO Ref, Remark):\n2024012600012345, UO/2026/101, Approved\n2024012600067890'}
                      style={{ ...styles.input, width: '100%', fontFamily: 'monospace', fontSize: '12px', resize: 'vertical' }}
                    />
                    <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
                      <button type="button" style={styles.primaryBtn} onClick={handleBulkSavePermissions}>
                        <ShieldCheck size={13} /> Save Bulk PRN Permissions
                      </button>
                    </div>
                  </>
                ) : (
                  <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
                    <button type="button" style={styles.primaryBtn} onClick={handleSaveSinglePermission}>
                      <ShieldCheck size={13} /> Flag University Permission
                    </button>
                  </div>
                )}
              </div>

              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
                <div style={{ fontSize: '12.5px', fontWeight: 800, color: 'var(--ink)' }}>
                  Saved PRN Permissions ({prnPermissions.length})
                </div>
                <input
                  type="text"
                  value={permSearch}
                  onChange={(e) => setPermSearch(e.target.value)}
                  placeholder="Search PRN, UO ref, note..."
                  style={{ ...styles.input, maxWidth: '240px', padding: '6px 10px', fontSize: '12px' }}
                />
              </div>

              {prnPermissions.length === 0 ? (
                <div style={{ padding: '18px', borderRadius: '10px', border: '1px dashed var(--line)', textAlign: 'center', fontSize: '12.5px', color: 'var(--muted)' }}>
                  No PRN exemptions saved yet. Add a PRN above or click &ldquo;Mark University Permitted&rdquo; on any flagged student card.
                </div>
              ) : (
                <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                  {prnPermissions
                    .filter((p) => {
                      const q = permSearch.trim().toLowerCase();
                      if (!q) return true;
                      return (
                        p.prn.toLowerCase().includes(q) ||
                        (p.orderRef || '').toLowerCase().includes(q) ||
                        (p.note || '').toLowerCase().includes(q) ||
                        (p.ruleId || '').toLowerCase().includes(q)
                      );
                    })
                    .map((p) => {
                      const ruleLabel = p.ruleId === '*'
                        ? 'All Restriction Rules'
                        : paperPermissionOptions.find((o) => o.id === p.ruleId)?.label || (rulesConfig?.courseRestrictionRules || []).find((r) => r.id === p.ruleId)?.name || p.ruleId;
                      const inVault = allStudents.some((st) => String(st.prn || '').toUpperCase() === p.prn);
                      return (
                        <div
                          key={`${p.prn}||${p.ruleId}`}
                          style={{
                            display: 'flex',
                            justifyContent: 'space-between',
                            alignItems: 'center',
                            gap: '10px',
                            flexWrap: 'wrap',
                            padding: '9px 12px',
                            borderRadius: '9px',
                            border: '1px solid var(--line)',
                            backgroundColor: 'var(--bg)',
                            fontSize: '12px'
                          }}
                        >
                          <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                            <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                              <code style={{ fontWeight: 800, color: 'var(--ink)' }}>{p.prn}</code>
                              <span style={{
                                padding: '1px 7px',
                                borderRadius: '999px',
                                fontSize: '10.5px',
                                fontWeight: 700,
                                backgroundColor: inVault ? 'rgba(5, 150, 105, 0.14)' : 'var(--surface-subtle)',
                                color: inVault ? '#047857' : 'var(--muted)'
                              }}>
                                {inVault ? 'In Vault' : 'Not Loaded'}
                              </span>
                              {p.orderRef && (
                                <span style={{ color: 'var(--success-ink)', fontWeight: 700 }}>Ref: {p.orderRef}</span>
                              )}
                            </div>
                            <div style={{ fontSize: '11.5px', color: 'var(--muted)' }}>
                              {ruleLabel}{p.note ? ` · ${p.note}` : ''}
                            </div>
                          </div>
                          <div style={{ display: 'flex', gap: '6px' }}>
                            <button
                              type="button"
                              style={{ ...styles.btn, padding: '4px 9px', fontSize: '11px' }}
                              onClick={() => openPermissionModalForStudent(p.prn, p.ruleId, p)}
                            >
                              Edit
                            </button>
                            <button
                              type="button"
                              style={{ ...styles.btn, padding: '4px 9px', fontSize: '11px', color: 'var(--rose-ink)', borderColor: 'rgba(225, 29, 72, 0.35)' }}
                              onClick={() => handleRevokePermission(p.prn, p.ruleId)}
                            >
                              <Trash2 size={11} /> Revoke
                            </button>
                          </div>
                        </div>
                      );
                    })}
                </div>
              )}
            </div>

            <div style={{
              padding: '12px 20px',
              borderTop: '1px solid var(--line)',
              backgroundColor: 'var(--surface-subtle, var(--bg))',
              display: 'flex',
              justifyContent: 'flex-end'
            }}>
              <button type="button" style={styles.btn} onClick={() => setPermissionsModalOpen(false)}>
                Close
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Configurable FYUGP / FYIMP / SLL Stream & Audit Rules Modal */}
      {rulesModalOpen && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(7, 12, 20, 0.72)',
            backdropFilter: 'blur(4px)',
            zIndex: 3700,
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            padding: '16px'
          }}
          onClick={() => setRulesModalOpen(false)}
        >
          <div
            style={{
              backgroundColor: 'var(--bg)',
              border: '1px solid var(--line)',
              borderRadius: '16px',
              width: '1040px',
              maxWidth: '96vw',
              maxHeight: '92vh',
              overflowY: 'auto',
              padding: '20px',
              boxShadow: '0 24px 60px rgba(0,0,0,0.4)'
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <FyugpRulesEditor
              onSaved={(saved) => {
                setRulesConfig(saved);
                setFilterProgrammeTag('ALL');
                setSheetStreamFilter('ALL');
                setBanner({
                  type: 'success',
                  text: 'Updated FYUGP / FYIMP / SLL stream & audit rules — all student pathways and exit checks recalculated live.'
                });
              }}
              onClose={() => setRulesModalOpen(false)}
            />
          </div>
        </div>
      )}
    </div>
  );
};

export default StudentCourseAggregatorPage;
