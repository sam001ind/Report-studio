import { useState, useMemo, useEffect, useRef, useCallback } from 'react';
import { useNavigate } from 'react-router-dom';
import * as XLSX from 'xlsx';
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
  Cloud,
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
  Copy,
  Check,
  Database
} from 'lucide-react';
import { useAuth } from '../context/AuthContext';
import { supabase } from '../supabaseClient';
import ThemeToggle from '../components/ThemeToggle';
import { parseAdmissionWideWorkbookBuffer } from '../utils/excelParser';
import { downloadGuidedExcelTemplate, EXCEL_IMPORT_TEMPLATES } from '../utils/excelTemplateBuilder';
import {
  extractStudentCoursesFromWorkbook,
  mergeStudentCourseEntries,
  aggregateCoursesByStudent,
  buildAggregatedStudentWorkbook,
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
  STUDENT_COURSE_SQL_SETUP,
  fetchStudentCoursesFromSupabase,
  upsertStudentCoursesInSupabase,
  deleteStudentCoursesFromSupabase,
  deleteStudentCoursesBySourceFilesFromSupabase,
  getStudentCourseStorageMode,
  setStudentCourseStorageMode,
  saveEntriesToIndexedDb,
  loadEntriesFromIndexedDb,
  getIndexedDbBackupMeta,
  buildStudentCourseBackupBlob,
  parseStudentCourseBackupBytes
} from '../utils/studentCourseStorage';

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

const StudentCourseAggregatorPage = () => {
  const navigate = useNavigate();
  const { user } = useAuth();
  const fileInputRef = useRef(null);
  const backupFileInputRef = useRef(null);

  const [storageMode, setStorageMode] = useState(() => getStudentCourseStorageMode()); // 'cloud' | 'local'
  const [idbBackupMeta, setIdbBackupMeta] = useState(null);
  const [rawEntries, setRawEntries] = useState([]);
  const rawEntriesRef = useRef([]);
  const hasLocalMutationRef = useRef(false);
  const mutationQueueRef = useRef(Promise.resolve());
  const [loadingInitial, setLoadingInitial] = useState(true);
  const [fetchProgress, setFetchProgress] = useState(null); // { done, total } | null
  const [isProcessing, setIsProcessing] = useState(false);
  const [isSyncing, setIsSyncing] = useState(false);
  const [syncProgress, setSyncProgress] = useState(null); // { done, total } | null
  const [syncSource, setSyncSource] = useState('idle'); // 'supabase_table' | 'supabase_configs' | 'encrypted_cache' | 'idle'
  const [isDragOver, setIsDragOver] = useState(false);
  const [showDropzone, setShowDropzone] = useState(true);
  const [banner, setBanner] = useState(null); // { type: 'success' | 'error' | 'info', text }
  const [sqlCopied, setSqlCopied] = useState(false);
  const [showSqlModal, setShowSqlModal] = useState(false);

  // View & Filter states
  const [groupMode, setGroupMode] = useState('prn_seat'); // 'prn_seat' | 'prn_only'
  const [viewMode, setViewMode] = useState('cards'); // 'cards' | 'table'
  const [sortBy, setSortBy] = useState('terms_desc'); // 'terms_desc' | 'prn' | 'courses_desc'
  const [searchQuery, setSearchQuery] = useState('');
  const [filterSemester, setFilterSemester] = useState('ALL');
  const [filterTerm, setFilterTerm] = useState('ALL');
  const [filterSourceFile, setFilterSourceFile] = useState('ALL');
  const [filterFaculty, setFilterFaculty] = useState('ALL');
  const [filterUserType, setFilterUserType] = useState('ALL');
  const [filterImportType, setFilterImportType] = useState('ALL');
  const [multiTermOnly, setMultiTermOnly] = useState(false);

  // Programme Terms Manager Modal
  const [termsModalOpen, setTermsModalOpen] = useState(false);
  const [termModalSearch, setTermModalSearch] = useState('');
  const [selectedTermsForDelete, setSelectedTermsForDelete] = useState([]);

  // Uploaded Sheets / Files Manager Modal
  const [sheetsModalOpen, setSheetsModalOpen] = useState(false);
  const [sheetModalSearch, setSheetModalSearch] = useState('');
  const [selectedSheetsForDelete, setSelectedSheetsForDelete] = useState([]);
  const [confirmDeleteSheet, setConfirmDeleteSheet] = useState(null);

  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(25);
  const [expandedCards, setExpandedCards] = useState({});
  const [selectedStudentKey, setSelectedStudentKey] = useState(null);

  // Bulk selection & confirmations
  const [selectedKeys, setSelectedKeys] = useState([]);
  const [confirmBulkDelete, setConfirmBulkDelete] = useState(false);
  const [confirmFilteredDelete, setConfirmFilteredDelete] = useState(false);
  const [confirmClearAll, setConfirmClearAll] = useState(false);
  const [confirmDeleteTerm, setConfirmDeleteTerm] = useState(null);

  // Bulk Add / Paste Modal
  const [bulkAddOpen, setBulkAddOpen] = useState(false);
  const [bulkAddTab, setBulkAddTab] = useState('paste'); // 'paste' | 'single'
  const [pasteText, setPasteText] = useState('');
  const [manualForm, setManualForm] = useState(EMPTY_MANUAL_FORM);

  const commitEntriesState = (nextEntries) => {
    rawEntriesRef.current = nextEntries;
    setRawEntries(nextEntries);
  };

  const syncIndexedDbSnapshot = useCallback(async (entriesList) => {
    const res = await saveEntriesToIndexedDb(entriesList, user?.id);
    if (res?.ok) {
      setIdbBackupMeta({ count: res.count, savedAt: res.savedAt });
    }
    return res;
  }, [user?.id]);

  const loadSavedEntries = useCallback(async (force = false, explicitMode = null) => {
    const activeMode = explicitMode || storageMode;
    setLoadingInitial(true);
    setFetchProgress(null);

    if (activeMode === 'local') {
      const idbRes = await loadEntriesFromIndexedDb(user?.id, (prog) => {
        setFetchProgress(prog);
      });
      if (force || !hasLocalMutationRef.current) {
        const loaded = idbRes.entries || [];
        rawEntriesRef.current = loaded;
        setRawEntries(loaded);
        setSyncSource('local_indexeddb');
        if (loaded.length > 0) {
          setIdbBackupMeta({ count: loaded.length, savedAt: idbRes.savedAt || '' });
          setShowDropzone(false);
        } else {
          setShowDropzone(true);
        }
      }
      setFetchProgress(null);
      setLoadingInitial(false);
      return;
    }

    const res = await fetchStudentCoursesFromSupabase(supabase, user?.id, (prog) => {
      setFetchProgress(prog);
    });
    if (force || !hasLocalMutationRef.current) {
      const loaded = res.entries || [];
      rawEntriesRef.current = loaded;
      setRawEntries(loaded);
      setSyncSource(res.source || 'idle');
      if (loaded.length > 0) {
        setShowDropzone(false);
        syncIndexedDbSnapshot(loaded);
      } else {
        const meta = await getIndexedDbBackupMeta(user?.id);
        setIdbBackupMeta(meta);
      }
      if (res.error) {
        setBanner({
          type: 'error',
          text: `Could not reach Supabase (${res.error}). Loaded ${loaded.length.toLocaleString()} cached records locally.`
        });
      }
    }
    setFetchProgress(null);
    setLoadingInitial(false);
  }, [storageMode, user?.id, syncIndexedDbSnapshot]);

  useEffect(() => {
    loadSavedEntries(false);
  }, [loadSavedEntries]);

  const handleToggleStorageMode = async (nextMode) => {
    const cleanMode = nextMode === 'local' ? 'local' : 'cloud';
    setStudentCourseStorageMode(cleanMode);
    setStorageMode(cleanMode);

    if (cleanMode === 'local') {
      if (rawEntriesRef.current.length > 0) {
        setIsSyncing(true);
        const snapRes = await syncIndexedDbSnapshot(rawEntriesRef.current);
        setIsSyncing(false);
        setSyncSource('local_indexeddb');
        setBanner({
          type: snapRes?.ok ? 'success' : 'info',
          text: snapRes?.ok
            ? `Switched to Local Backup Mode (Fast Testing): ${snapRes.count.toLocaleString()} entries stored in encrypted IndexedDB. Page reloads and edits now run locally without Supabase.`
            : 'Switched to Local Backup Mode (Fast Testing). Supabase calls are paused for local testing.'
        });
      } else {
        await loadSavedEntries(true, 'local');
      }
      return;
    }

    await loadSavedEntries(true, 'cloud');
  };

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
        text: `Downloaded fast local backup (${count.toLocaleString()} rows) and updated IndexedDB cache.`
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
      setStudentCourseStorageMode('local');
      setStorageMode('local');
      setSyncSource('local_indexeddb');
      await syncIndexedDbSnapshot(parsed.entries);
      setBanner({
        type: 'success',
        text: `Loaded ${parsed.count.toLocaleString()} entries from local backup "${file.name}" into Local Backup Mode (Supabase skipped).`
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
      setSyncProgress({ done: 0, total: mergedRes.addedEntries.length });

      if (storageMode === 'local') {
        const snapRes = await syncIndexedDbSnapshot(mergedRes.entries);
        setIsSyncing(false);
        setSyncProgress(null);
        setSyncSource('local_indexeddb');
        const detail = `${summaryPrefix}: added ${mergedRes.addedCount.toLocaleString()} new entries, skipped ${mergedRes.duplicateCount.toLocaleString()} duplicates.`;
        setBanner({
          type: snapRes?.ok ? 'success' : 'info',
          text: `${detail} Combined total: ${mergedRes.entries.length.toLocaleString()} entries saved in Local Backup (Supabase skipped).`
        });
        setShowDropzone(false);
        return;
      }

      const syncRes = await upsertStudentCoursesInSupabase(
        supabase,
        mergedRes.addedEntries,
        mergedRes.entries,
        user?.id,
        user?.email,
        (prog) => setSyncProgress(prog)
      );

      setIsSyncing(false);
      setSyncProgress(null);
      syncIndexedDbSnapshot(mergedRes.entries);

      const detail = `${summaryPrefix}: added ${mergedRes.addedCount.toLocaleString()} new entries, skipped ${mergedRes.duplicateCount.toLocaleString()} duplicates.`;
      if (syncRes.ok) {
        setSyncSource(syncRes.source);
        setBanner({
          type: 'success',
          text: `${detail} Combined total: ${mergedRes.entries.length.toLocaleString()} entries saved to Supabase.`
        });
      } else {
        setSyncSource('encrypted_cache');
        setBanner({
          type: 'info',
          text: `${detail} Combined total: ${mergedRes.entries.length.toLocaleString()} entries active locally (${syncRes.error || 'Supabase sync pending'}).`
        });
      }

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
      setSyncProgress(clearAll ? null : { done: 0, total: signaturesToDelete.length });

      if (storageMode === 'local') {
        await syncIndexedDbSnapshot(delResult.remaining);
        setIsSyncing(false);
        setSyncProgress(null);
        setSyncSource('local_indexeddb');
        setBanner({
          type: 'success',
          text: `${summaryText} Removed ${delResult.removedCount.toLocaleString()} entries from Local Backup (${delResult.remaining.length.toLocaleString()} remaining).`
        });
        if (delResult.remaining.length === 0) {
          setFilterTerm('ALL');
          setFilterSemester('ALL');
          setFilterSourceFile('ALL');
          setShowDropzone(true);
        }
        setPage(1);
        return;
      }

      const syncRes = await deleteStudentCoursesFromSupabase(
        supabase,
        signaturesToDelete,
        delResult.remaining,
        user?.id,
        { clearAll, onProgress: (prog) => setSyncProgress(prog) }
      );

      setIsSyncing(false);
      setSyncProgress(null);
      syncIndexedDbSnapshot(delResult.remaining);

      if (syncRes.ok) {
        setSyncSource(syncRes.source);
        setBanner({
          type: 'success',
          text: `${summaryText} Removed ${delResult.removedCount.toLocaleString()} entries from Supabase (${syncRes.count.toLocaleString()} remaining).`
        });
      } else {
        setSyncSource('encrypted_cache');
        setBanner({
          type: 'info',
          text: `${summaryText} Removed ${delResult.removedCount.toLocaleString()} entries locally (${syncRes.error || 'Supabase sync pending'}).`
        });
      }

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
      let incomingAll = [];
      let processedFiles = 0;
      const skippedFiles = [];

      for (const file of files) {
        try {
          if (/\.(rsbackup\.json(\.gz)?|json\.gz)$/i.test(file.name)) {
            await handleLoadBackupFile(file);
            return;
          }
          const buf = await file.arrayBuffer();
          const { workbook } = await parseAdmissionWideWorkbookBuffer(buf, file.name);
          const { entries } = extractStudentCoursesFromWorkbook(workbook, file.name);
          if (entries.length > 0) {
            processedFiles += 1;
            incomingAll = incomingAll.concat(entries);
          } else {
            skippedFiles.push(file.name);
          }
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
      setSelectedSheetsForDelete([]);
      setConfirmDeleteSheet(null);
      setConfirmBulkDelete(false);
      setConfirmFilteredDelete(false);
      if (targets.includes(filterSourceFile)) {
        setFilterSourceFile('ALL');
      }
      setIsSyncing(true);

      const label = targets.length === 1 ? `sheet "${targets[0]}"` : `${targets.length} uploaded sheets`;
      if (storageMode === 'local') {
        await syncIndexedDbSnapshot(delResult.remaining);
        setIsSyncing(false);
        setSyncProgress(null);
        setSyncSource('local_indexeddb');
        setBanner({
          type: 'success',
          text: `Removed ${label} from Local Backup (${delResult.removedCount.toLocaleString()} entries deleted, ${delResult.remaining.length.toLocaleString()} remaining).`
        });
        if (delResult.remaining.length === 0) {
          setFilterTerm('ALL');
          setFilterSemester('ALL');
          setFilterSourceFile('ALL');
          setShowDropzone(true);
        }
        setPage(1);
        return;
      }

      const syncRes = await deleteStudentCoursesBySourceFilesFromSupabase(
        supabase,
        targets,
        delResult.remaining,
        user?.id,
        (prog) => setSyncProgress(prog)
      );

      setIsSyncing(false);
      setSyncProgress(null);
      syncIndexedDbSnapshot(delResult.remaining);

      if (syncRes.ok) {
        setSyncSource(syncRes.source);
        setBanner({
          type: 'success',
          text: `Removed ${label} (${delResult.removedCount.toLocaleString()} entries deleted from Supabase, ${syncRes.count.toLocaleString()} remaining).`
        });
      } else {
        setSyncSource('encrypted_cache');
        setBanner({
          type: 'info',
          text: `Removed ${label} locally (${delResult.removedCount.toLocaleString()} entries; ${syncRes.error || 'Supabase sync pending'}).`
        });
      }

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
    for (const e of rawEntries) {
      const f = e.sourceFile || 'Unspecified Upload Batch';
      let rec = map.get(f);
      if (!rec) {
        rec = { name: f, count: 0, studentKeys: new Set(), terms: new Set() };
        map.set(f, rec);
      }
      rec.count += 1;
      rec.studentKeys.add(`${(e.prn || '').toUpperCase()}||${(e.seatNumber || '').toUpperCase()}`);
      if (e.programTermName) rec.terms.add(e.programTermName);
    }
    return Array.from(map.values())
      .map((r) => ({
        name: r.name,
        count: r.count,
        studentCount: r.studentKeys.size,
        termCount: r.terms.size,
        termsSample: Array.from(r.terms).slice(0, 2).map(extractDistinctTermBadge)
      }))
      .sort((a, b) => b.count - a.count || a.name.localeCompare(b.name));
  }, [rawEntries]);

  const facultyOptions = useMemo(
    () => Array.from(new Set(rawEntries.map((e) => e.faculty).filter(Boolean))).sort(),
    [rawEntries]
  );

  const userTypeOptions = useMemo(
    () => Array.from(new Set(rawEntries.map((e) => e.userType).filter(Boolean))).sort(),
    [rawEntries]
  );

  const importTypeOptions = useMemo(
    () => Array.from(new Set(rawEntries.map((e) => e.importType).filter(Boolean))).sort(),
    [rawEntries]
  );

  const entryScopedRaw = useMemo(() => {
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

  const filteredStudents = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const list = allStudents.filter((st) => {
      if (filterSemester !== 'ALL' && !st.termsBreakdown.some((tb) => tb.semesterBadge === filterSemester)) {
        return false;
      }
      if (filterTerm !== 'ALL' && !st.programTerms.includes(filterTerm)) return false;
      if (multiTermOnly && st.totalTerms < 2) return false;
      if (!q) return true;
      if (st.prn.toLowerCase().includes(q)) return true;
      if (st.seatNumbers.some((s) => s.toLowerCase().includes(q))) return true;
      if (st.faculties.some((f) => f.toLowerCase().includes(q))) return true;
      if (st.adecNames.some((a) => a.toLowerCase().includes(q))) return true;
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
    return list;
  }, [allStudents, filterSemester, filterTerm, multiTermOnly, searchQuery, sortBy]);

  const selectedStudent = useMemo(
    () => (selectedStudentKey ? allStudents.find((s) => s.studentKey === selectedStudentKey) || null : null),
    [allStudents, selectedStudentKey]
  );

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
    const heavy = allStudents.filter((st) => st.totalEntries > 80);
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

  const handleExportWorkbook = (targetStudents = filteredStudents, targetEntries = entryScopedRaw, filePrefix = 'Student_Aggregated_Courses') => {
    const wb = buildAggregatedStudentWorkbook(targetStudents, targetEntries);
    const stamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `${filePrefix}_${stamp}.xlsx`);
  };

  const toggleExpandCard = (studentKey) => {
    setExpandedCards((prev) => ({ ...prev, [studentKey]: !prev[studentKey] }));
  };

  const handleCopySql = async () => {
    try {
      await navigator.clipboard.writeText(STUDENT_COURSE_SQL_SETUP);
      setSqlCopied(true);
      setTimeout(() => setSqlCopied(false), 2500);
    } catch {
      // Fallback handled by modal textarea
    }
  };

  const storagePillInfo = useMemo(() => {
    if (loadingInitial) {
      const progLabel =
        fetchProgress && fetchProgress.total > 0
          ? `${storageMode === 'local' ? 'Loading Local Backup' : 'Fetching DB'} (${fetchProgress.done.toLocaleString()} / ~${fetchProgress.total.toLocaleString()})...`
          : storageMode === 'local'
            ? 'Loading Local Backup...'
            : 'Fetching DB...';
      return { label: progLabel, tone: '#0284c7', bg: 'rgba(2, 132, 199, 0.12)', isCloud: storageMode !== 'local' };
    }
    if (isSyncing) {
      const progLabel =
        syncProgress && syncProgress.total > 0
          ? `${storageMode === 'local' ? 'Saving Local Backup' : 'Saving to Supabase'} (${syncProgress.done.toLocaleString()} / ${syncProgress.total.toLocaleString()})...`
          : storageMode === 'local'
            ? 'Saving Local Backup...'
            : 'Saving to Supabase...';
      return { label: progLabel, tone: '#d97706', bg: 'rgba(245, 158, 11, 0.12)', isCloud: storageMode !== 'local' };
    }
    if (storageMode === 'local' || syncSource === 'local_indexeddb') {
      return { label: 'Local Backup Mode (Fast)', tone: '#7c3aed', bg: 'rgba(124, 58, 237, 0.12)', isCloud: false };
    }
    if (syncSource === 'supabase_table') {
      return { label: 'Supabase Table Synced', tone: '#059669', bg: 'rgba(16, 185, 129, 0.12)', isCloud: true };
    }
    if (syncSource === 'supabase_configs') {
      return { label: 'Saved in Supabase (Cloud)', tone: '#0284c7', bg: 'rgba(2, 132, 199, 0.12)', isCloud: true };
    }
    if (syncSource === 'encrypted_cache') {
      return { label: 'AES-256 Vault Active', tone: '#0284c7', bg: 'rgba(2, 132, 199, 0.12)', isCloud: false };
    }
    return { label: 'Ready to Sync', tone: 'var(--muted)', bg: 'var(--surface-subtle)', isCloud: false };
  }, [loadingInitial, fetchProgress, isSyncing, syncProgress, syncSource, storageMode]);

  const allPageSelected = pagedStudents.length > 0 && pagedStudents.every((s) => selectedKeySet.has(s.studentKey));

  return (
    <div style={styles.page}>
      {/* Top Sticky Bar */}
      <header style={styles.header}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '12px', flexWrap: 'wrap' }}>
          <button type="button" style={styles.btn} onClick={() => navigate('/')}>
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
              Saved persistently in Supabase against PRN &amp; Seat Number across logins &bull; Supports Bulk Add &amp; Bulk Delete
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
          <div style={{
            display: 'inline-flex',
            alignItems: 'center',
            padding: '2px',
            borderRadius: '9px',
            border: '1px solid var(--line)',
            backgroundColor: 'var(--surface-subtle)'
          }}>
            <button
              type="button"
              onClick={() => handleToggleStorageMode('cloud')}
              style={{
                border: 'none',
                borderRadius: '7px',
                padding: '5px 9px',
                fontSize: '11.5px',
                fontWeight: 700,
                cursor: 'pointer',
                display: 'inline-flex',
                alignItems: 'center',
                gap: '4px',
                backgroundColor: storageMode === 'cloud' ? 'var(--panel)' : 'transparent',
                color: storageMode === 'cloud' ? '#059669' : 'var(--muted)'
              }}
              title="Load & save live records against Supabase"
            >
              <Cloud size={12} /> Cloud
            </button>
            <button
              type="button"
              onClick={() => handleToggleStorageMode('local')}
              style={{
                border: 'none',
                borderRadius: '7px',
                padding: '5px 9px',
                fontSize: '11.5px',
                fontWeight: 700,
                cursor: 'pointer',
                display: 'inline-flex',
                alignItems: 'center',
                gap: '4px',
                backgroundColor: storageMode === 'local' ? 'var(--panel)' : 'transparent',
                color: storageMode === 'local' ? '#7c3aed' : 'var(--muted)'
              }}
              title="Use encrypted IndexedDB local backup (skips Supabase network requests for fast local testing)"
            >
              <HardDrive size={12} /> Local Backup
            </button>
          </div>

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
            onClick={() => setShowSqlModal(true)}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: '5px',
              padding: '5px 10px',
              borderRadius: '999px',
              fontSize: '11.5px',
              fontWeight: 700,
              backgroundColor: storagePillInfo.bg,
              color: storagePillInfo.tone,
              border: 'none',
              cursor: 'pointer'
            }}
            title="View Supabase database table status & SQL setup"
          >
            {storagePillInfo.isCloud ? <Cloud size={12} /> : <HardDrive size={12} />}
            {storagePillInfo.label}
          </button>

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

          {filteredStudents.length > 0 && (
            <button
              type="button"
              style={styles.primaryBtn}
              onClick={() => handleExportWorkbook()}
            >
              <Download size={14} /> Export Excel ({filteredStudents.length})
            </button>
          )}

          <ThemeToggle />
        </div>
      </header>

      <main style={styles.main}>
        {/* Optional dedicated table upgrade hint when still using configs fallback */}
        {syncSource === 'supabase_configs' && (
          <div style={{
            padding: '10px 14px',
            borderRadius: '11px',
            border: '1px solid rgba(2, 132, 199, 0.3)',
            backgroundColor: 'rgba(2, 132, 199, 0.08)',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            gap: '10px',
            flexWrap: 'wrap',
            fontSize: '12.5px'
          }}>
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: '7px' }}>
              <Database size={15} color="#0284c7" />
              <span>
                Data is currently saved in your Supabase account (<code>configs</code> backup). Create the dedicated{' '}
                <code>student_course_selections</code> table once for shared multi-staff queries &amp; fast bulk deletes.
              </span>
            </span>
            <button type="button" style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }} onClick={() => setShowSqlModal(true)}>
              View / Copy Supabase SQL
            </button>
          </div>
        )}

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
            color: '#92400e'
          }}>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '5px', flex: '1 1 420px' }}>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', fontWeight: 700 }}>
                <AlertCircle size={17} style={{ flexShrink: 0 }} />
                {dataQuality.truncatedIdCount > 0
                  ? `${dataQuality.truncatedIdCount.toLocaleString()} entries have scientific-notation or masked PRN/Seat values (e.g. "${dataQuality.sampleTruncatedId}").`
                  : `${largeMergedClusters.length} student key(s) each contain 80+ rows, causing multiple students to merge under the same PRN / Seat value.`}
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
              <strong>PRN</strong> &amp; <strong>Seat Number</strong> and stored in{' '}
              <strong>{storageMode === 'local' ? 'Local Encrypted IndexedDB Backup (Fast Testing)' : 'Supabase Cloud + Local IndexedDB Cache'}</strong>.
            </p>
          </section>
        )}

        {/* KPI Cards */}
        <section style={styles.kpiGrid}>
          <div style={styles.kpiCard}>
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: 'var(--muted)', letterSpacing: '0.04em' }}>
                Students Indexed ({groupMode === 'prn_seat' ? 'PRN + Seat' : 'PRN'})
              </div>
              <div style={{ fontSize: '25px', fontWeight: 800, marginTop: '4px' }}>
                {allStudents.length.toLocaleString()}
              </div>
            </div>
            <div style={{ padding: '10px', borderRadius: '11px', backgroundColor: 'rgba(99, 102, 241, 0.12)', color: '#6366f1' }}>
              <Users size={20} />
            </div>
          </div>

          <div style={styles.kpiCard}>
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: 'var(--muted)', letterSpacing: '0.04em' }}>
                Course Selections
              </div>
              <div style={{ fontSize: '25px', fontWeight: 800, marginTop: '4px' }}>
                {totalUniqueSelections.toLocaleString()}
              </div>
            </div>
            <div style={{ padding: '10px', borderRadius: '11px', backgroundColor: 'rgba(16, 185, 129, 0.12)', color: '#059669' }}>
              <BookOpen size={20} />
            </div>
          </div>

          <div style={styles.kpiCard}>
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: 'var(--muted)', letterSpacing: '0.04em' }}>
                Saved Programme Terms
              </div>
              <div style={{ fontSize: '25px', fontWeight: 800, marginTop: '4px' }}>
                {termStats.length}
              </div>
            </div>
            <div style={{ padding: '10px', borderRadius: '11px', backgroundColor: 'rgba(2, 132, 199, 0.12)', color: '#0284c7' }}>
              <Layers size={20} />
            </div>
          </div>

          <div style={styles.kpiCard}>
            <div>
              <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', color: 'var(--muted)', letterSpacing: '0.04em' }}>
                Saved Supabase Entries
              </div>
              <div style={{ fontSize: '25px', fontWeight: 800, marginTop: '4px' }}>
                {rawEntries.length.toLocaleString()}
              </div>
            </div>
            <div style={{ padding: '10px', borderRadius: '11px', backgroundColor: 'rgba(217, 119, 6, 0.12)', color: '#d97706' }}>
              <Database size={20} />
            </div>
          </div>
        </section>

        {/* Saved Programme Terms & Semesters Strip (Clean, compact even with 50+ terms) */}
        {termStats.length > 0 && (
          <section style={{ ...styles.card, padding: '14px 16px' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px', marginBottom: '12px' }}>
              <div>
                <div style={{ fontSize: '12.5px', fontWeight: 700 }}>
                  Saved Programme Terms ({termStats.length}) &bull; {semesterStats.length} Semester Group{semesterStats.length === 1 ? '' : 's'}
                </div>
                <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '2px' }}>
                  Filter by semester or individual programme, or open Term Manager to inspect &amp; bulk-delete batches.
                </div>
              </div>

              <div style={{ display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap' }}>
                <button
                  type="button"
                  style={{ ...styles.btn, padding: '6px 11px', fontSize: '12px' }}
                  onClick={() => setSheetsModalOpen(true)}
                >
                  <FileSpreadsheet size={13} /> Manage / Delete Sheets ({sourceFileStats.length})
                </button>
                <button
                  type="button"
                  style={{ ...styles.btn, padding: '6px 11px', fontSize: '12px' }}
                  onClick={() => setTermsModalOpen(true)}
                >
                  <Layers size={13} /> Manage / Delete Terms ({termStats.length})
                </button>
                <button type="button" style={{ ...styles.btn, padding: '6px 11px', fontSize: '12px' }} onClick={() => loadSavedEntries(true)}>
                  <RefreshCw size={12} /> {storageMode === 'local' ? 'Reload Local Backup' : 'Reload from Supabase'}
                </button>
                {confirmClearAll ? (
                  <div style={{ display: 'inline-flex', gap: '6px', alignItems: 'center' }}>
                    <span style={{ fontSize: '11.5px', color: '#dc2626', fontWeight: 700 }}>Delete ALL from Supabase?</span>
                    <button
                      type="button"
                      onClick={() => applyBulkDeleteSignatures([], 'Cleared all records.', { clearAll: true })}
                      style={{ ...styles.dangerBtn, padding: '5px 10px', fontSize: '11.5px' }}
                    >
                      Confirm Clear All
                    </button>
                    <button
                      type="button"
                      onClick={() => setConfirmClearAll(false)}
                      style={{ ...styles.btn, padding: '5px 10px', fontSize: '11.5px' }}
                    >
                      Cancel
                    </button>
                  </div>
                ) : (
                  <button
                    type="button"
                    onClick={() => setConfirmClearAll(true)}
                    style={{ ...styles.btn, padding: '6px 11px', fontSize: '12px', color: '#dc2626' }}
                  >
                    <Trash2 size={12} /> Clear All Saved
                  </button>
                )}
              </div>
            </div>

            <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
              <button
                type="button"
                onClick={() => { setFilterSemester('ALL'); setFilterTerm('ALL'); setPage(1); }}
                style={{
                  ...styles.btn,
                  padding: '5px 11px',
                  fontSize: '12px',
                  borderRadius: '999px',
                  backgroundColor: filterSemester === 'ALL' && filterTerm === 'ALL' ? 'var(--accent)' : 'var(--bg)',
                  color: filterSemester === 'ALL' && filterTerm === 'ALL' ? '#ffffff' : 'var(--ink)',
                  borderColor: filterSemester === 'ALL' && filterTerm === 'ALL' ? 'var(--accent)' : 'var(--line)'
                }}
              >
                All Semesters ({rawEntries.length.toLocaleString()})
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
                      padding: '5px 11px',
                      fontSize: '12px',
                      borderRadius: '999px',
                      backgroundColor: active ? 'var(--accent)' : 'var(--bg)',
                      color: active ? '#ffffff' : 'var(--ink)',
                      borderColor: active ? 'var(--accent)' : 'var(--line)'
                    }}
                  >
                    {sem.badge} &bull; {sem.termCount} {sem.termCount === 1 ? 'programme' : 'programmes'} ({sem.rowCount.toLocaleString()})
                  </button>
                );
              })}

              <select
                value={filterTerm}
                onChange={(e) => {
                  setFilterTerm(e.target.value);
                  setFilterSemester('ALL');
                  setPage(1);
                }}
                aria-label="Filter by specific Programme Term Name"
                style={{
                  ...styles.input,
                  marginLeft: 'auto',
                  minWidth: '280px',
                  maxWidth: '460px',
                  padding: '6px 10px',
                  fontSize: '12px',
                  fontWeight: 600
                }}
              >
                <option value="ALL">Specific Programme Term: All ({termStats.length})</option>
                {termStats.map((t) => (
                  <option key={t.name} value={t.name}>
                    {t.shortLabel} ({t.count.toLocaleString()} entries)
                  </option>
                ))}
              </select>
            </div>

            {sourceFileStats.length > 0 && (
              <div style={{ marginTop: '10px', paddingTop: '10px', borderTop: '1px dashed var(--line)', display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
                <span
                  style={{ fontSize: '11.5px', fontWeight: 700, color: 'var(--muted)' }}
                  title="Multi-sheet/ZIP uploads imported before sheet-level tagging share 1 outer batch filename; newly imported multi-sheet .xlsx/.zip files split per sheet."
                >
                  Uploaded Sheets Saved ({sourceFileStats.length}):
                </span>
                <button
                  type="button"
                  onClick={() => { setFilterSourceFile('ALL'); setPage(1); }}
                  style={{
                    ...styles.btn,
                    padding: '4px 10px',
                    fontSize: '11.5px',
                    borderRadius: '999px',
                    backgroundColor: filterSourceFile === 'ALL' ? 'var(--accent-soft)' : 'var(--bg)',
                    borderColor: filterSourceFile === 'ALL' ? 'var(--accent)' : 'var(--line)'
                  }}
                >
                  All Sheets
                </button>
                {sourceFileStats.map((sf) => {
                  const active = filterSourceFile === sf.name;
                  const confirming = confirmDeleteSheet === sf.name;
                  return (
                    <div
                      key={sf.name}
                      style={{
                        display: 'inline-flex',
                        alignItems: 'center',
                        gap: '4px',
                        padding: '3px 8px 3px 10px',
                        borderRadius: '999px',
                        border: `1px solid ${active ? 'var(--accent)' : 'var(--line)'}`,
                        backgroundColor: active ? 'var(--accent-soft)' : 'var(--bg)',
                        fontSize: '11.5px'
                      }}
                    >
                      <button
                        type="button"
                        onClick={() => { setFilterSourceFile(active ? 'ALL' : sf.name); setPage(1); }}
                        style={{
                          background: 'none',
                          border: 'none',
                          padding: 0,
                          cursor: 'pointer',
                          color: active ? 'var(--accent-glow, var(--accent))' : 'var(--ink)',
                          fontWeight: 700,
                          fontSize: '11.5px'
                        }}
                        title={`${sf.name} — ${sf.studentCount.toLocaleString()} students, ${sf.count.toLocaleString()} entries`}
                      >
                        {sf.name} ({sf.count.toLocaleString()})
                      </button>
                      {confirming ? (
                        <>
                          <button
                            type="button"
                            onClick={() => applyBulkDeleteBySourceFiles([sf.name])}
                            style={{
                              border: 'none',
                              borderRadius: '999px',
                              padding: '2px 7px',
                              fontSize: '10px',
                              fontWeight: 700,
                              backgroundColor: '#dc2626',
                              color: '#ffffff',
                              cursor: 'pointer'
                            }}
                          >
                            Remove
                          </button>
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteSheet(null)}
                            style={{ background: 'none', border: 'none', cursor: 'pointer', color: 'var(--muted)', padding: '2px' }}
                          >
                            <X size={11} />
                          </button>
                        </>
                      ) : (
                        <button
                          type="button"
                          onClick={() => setConfirmDeleteSheet(sf.name)}
                          title={`Delete all rows uploaded from "${sf.name}"`}
                          style={{ background: 'none', border: 'none', cursor: 'pointer', color: 'var(--muted)', padding: '2px', display: 'flex' }}
                        >
                          <X size={12} />
                        </button>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </section>
        )}

        {/* Filter & Controls Toolbar */}
        {rawEntries.length > 0 && (
          <section style={{ ...styles.card, padding: '14px 16px', display: 'flex', flexDirection: 'column', gap: '12px' }}>
            <div style={{ display: 'flex', gap: '10px', flexWrap: 'wrap', alignItems: 'center' }}>
              <div style={{ position: 'relative', flex: '1 1 260px' }}>
                <Search size={14} style={{ position: 'absolute', left: '11px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => { setSearchQuery(e.target.value); setPage(1); }}
                  placeholder="Search by PRN, Seat Number, Course Code, Course Name, Bundle #, ADEC..."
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
                <option value="prn">Sort: PRN Ascending</option>
                <option value="courses_desc">Sort: Most Courses First</option>
              </select>
            </div>

            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px', paddingTop: '8px', borderTop: '1px solid var(--line)' }}>
              <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
                <span style={{ fontSize: '12px', fontWeight: 700, color: 'var(--muted)' }}>Group Student By:</span>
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
                  PRN + Seat Number Pair
                </button>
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
                  PRN Only (Combine Seat Numbers)
                </button>

                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12px', fontWeight: 600, marginLeft: '6px', cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={multiTermOnly}
                    onChange={(e) => { setMultiTermOnly(e.target.checked); setPage(1); }}
                  />
                  Multi-Term Only (2+ Terms)
                </label>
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
                      title="Bulk delete all currently filtered students from Supabase"
                    >
                      <Trash2 size={12} /> Delete Filtered ({filteredStudents.length})
                    </button>
                  )
                )}

                <button
                  type="button"
                  onClick={() => setViewMode('cards')}
                  style={{
                    ...styles.btn,
                    padding: '5px 10px',
                    fontSize: '12px',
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
                    fontSize: '12px',
                    backgroundColor: viewMode === 'table' ? 'var(--accent-soft)' : 'var(--bg)',
                    borderColor: viewMode === 'table' ? 'var(--accent)' : 'var(--line)',
                    color: viewMode === 'table' ? 'var(--accent-glow, var(--accent))' : 'var(--ink)'
                  }}
                >
                  <TableIcon size={13} /> Table
                </button>
              </div>
            </div>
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
                    <Trash2 size={13} /> Confirm Delete from Supabase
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
          <div style={{ ...styles.card, textAlign: 'center', padding: '48px', color: 'var(--muted)' }}>
            <div style={{ fontWeight: 700, color: 'var(--ink)', marginBottom: '6px' }}>
              {storageMode === 'local'
                ? 'Loading student course selections from Local Encrypted Backup (IndexedDB)...'
                : 'Loading saved student course selections from Supabase...'}
            </div>
            {fetchProgress && fetchProgress.total > 0 ? (
              <div style={{ fontSize: '13px' }}>
                {storageMode === 'local' ? 'Restored' : 'Fetched'}{' '}
                <strong>{fetchProgress.done.toLocaleString()}</strong> / ~
                <strong>{fetchProgress.total.toLocaleString()}</strong> records
                {storageMode === 'local' ? ' from local vault' : ' (parallel keyset cursor sync)'}
              </div>
            ) : (
              <div style={{ fontSize: '13px' }}>
                {storageMode === 'local' ? 'Decrypting IndexedDB chunks...' : 'Initializing parallel cursor streams...'}
              </div>
            )}
          </div>
        ) : rawEntries.length === 0 ? (
          <div style={{ ...styles.card, textAlign: 'center', padding: '44px 24px', color: 'var(--muted)' }}>
            <GraduationCap size={34} style={{ opacity: 0.65, marginBottom: '8px' }} />
            <h3 style={{ margin: '0 0 6px 0', color: 'var(--ink)', fontSize: '16px' }}>
              {storageMode === 'local'
                ? 'No Data in Current Tab Local Backup Yet'
                : 'No Student Course Data Saved in Supabase Yet'}
            </h3>
            <p style={{ margin: '0 auto 14px', maxWidth: '600px', fontSize: '13px', lineHeight: 1.55 }}>
              {storageMode === 'local'
                ? 'Local Backup Mode skips Supabase for fast offline testing. Load a saved .rsbackup.json.gz snapshot file in ~1s, upload Excel files, or pull once from Supabase.'
                : 'Upload your Programme Term Excel/CSV files or click Bulk Paste / Quick Add. All uploaded student courses are saved to Supabase against PRN and Seat Number.'}
              {idbBackupMeta?.count > 0 && ` (Last IndexedDB backup: ${idbBackupMeta.count.toLocaleString()} entries)`}
            </p>
            <div style={{ display: 'flex', justifyContent: 'center', gap: '10px', flexWrap: 'wrap' }}>
              <button
                type="button"
                style={styles.btn}
                onClick={() => backupFileInputRef.current?.click()}
              >
                <HardDrive size={14} /> Load Backup File (.json.gz)
              </button>
              {storageMode === 'local' && (
                <button
                  type="button"
                  style={styles.btn}
                  onClick={() => handleToggleStorageMode('cloud')}
                >
                  <Cloud size={14} /> Pull from Supabase Cloud
                </button>
              )}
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
                      <div style={{
                        padding: '6px 12px',
                        borderRadius: '9px',
                        backgroundColor: 'var(--panel)',
                        border: '1px solid var(--line)',
                        color: 'var(--ink)',
                        fontWeight: 700,
                        fontSize: '12.5px'
                      }}>
                        Seat No: {st.seatNumbers.join(', ') || 'N/A'}
                      </div>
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

                  {/* Terms & Selected Courses Grid */}
                  <div style={{ padding: '14px 18px', display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    {st.termsBreakdown.map((term) => (
                      <div key={term.programTermName} style={{
                        border: '1px solid var(--line)',
                        borderRadius: '11px',
                        padding: '11px 13px',
                        backgroundColor: 'var(--bg)'
                      }}>
                        <div style={{
                          display: 'flex',
                          justifyContent: 'space-between',
                          alignItems: 'center',
                          flexWrap: 'wrap',
                          gap: '8px',
                          marginBottom: '9px'
                        }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                            <span style={{
                              padding: '3px 9px',
                              borderRadius: '999px',
                              backgroundColor: 'var(--accent-soft)',
                              color: 'var(--accent-glow, var(--accent))',
                              fontSize: '11px',
                              fontWeight: 800
                            }}>
                              {term.semesterBadge}
                            </span>
                            <span style={{ fontSize: '12.5px', fontWeight: 700, color: 'var(--ink)' }}>
                              {term.programTermName}
                            </span>
                          </div>
                          <span style={{ fontSize: '11.5px', color: 'var(--muted)', fontWeight: 600 }}>
                            {term.courses.length} {term.courses.length === 1 ? 'Course Selected' : 'Courses Selected'}
                          </span>
                        </div>

                        <div style={{
                          display: 'grid',
                          gridTemplateColumns: 'repeat(auto-fill, minmax(290px, 1fr))',
                          gap: '9px'
                        }}>
                          {term.courses.map((course) => (
                            <div
                              key={course.courseKey}
                              style={{
                                backgroundColor: 'var(--panel)',
                                border: '1px solid var(--line)',
                                borderRadius: '9px',
                                padding: '10px 12px',
                                display: 'flex',
                                flexDirection: 'column',
                                gap: '5px'
                              }}
                            >
                              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', gap: '8px' }}>
                                <span style={{
                                  fontFamily: 'monospace',
                                  fontSize: '12px',
                                  fontWeight: 800,
                                  color: 'var(--accent-glow, var(--accent))'
                                }}>
                                  {course.courseCode || 'NO CODE'}
                                </span>
                                {course.latestMarks !== '' && (
                                  <span style={{
                                    padding: '2px 7px',
                                    borderRadius: '6px',
                                    backgroundColor: 'rgba(16, 185, 129, 0.12)',
                                    color: '#059669',
                                    fontSize: '11px',
                                    fontWeight: 800
                                  }}>
                                    Marks: {course.latestMarks}
                                    {(course.amMaxMarks || course.atMaxMarks) ? ` / ${course.amMaxMarks || course.atMaxMarks}` : ''}
                                  </span>
                                )}
                              </div>

                              <div style={{ fontSize: '12.5px', fontWeight: 700, lineHeight: 1.35 }}>
                                {course.courseName || 'Unnamed Course'}
                              </div>

                              <div style={{ fontSize: '11px', color: 'var(--muted)', display: 'flex', flexWrap: 'wrap', gap: '6px' }}>
                                {course.section && <span>Sec: <strong>{course.section}</strong></span>}
                                {course.methodsSummary && <span>&bull; {course.methodsSummary}</span>}
                                {course.latestRemark && <span>&bull; {course.latestRemark}</span>}
                              </div>

                              {isExpanded && (
                                <div style={{
                                  marginTop: '6px',
                                  paddingTop: '6px',
                                  borderTop: '1px dashed var(--line)',
                                  fontSize: '11px',
                                  color: 'var(--muted)',
                                  display: 'flex',
                                  flexDirection: 'column',
                                  gap: '4px'
                                }}>
                                  {course.entries.map((en, idx) => (
                                    <div key={`${en.entrySignature}_${idx}`} style={{
                                      padding: '4px 6px',
                                      borderRadius: '6px',
                                      backgroundColor: 'var(--bg)'
                                    }}>
                                      <div>
                                        <strong>{[en.assessmentType, en.assessmentMethod, en.teachingLearningMethod].filter(Boolean).join(' · ') || 'Entry'}</strong>
                                        {en.marks ? ` — Marks: ${en.marks}` : ''}
                                        {en.remark ? ` (${en.remark})` : ''}
                                      </div>
                                      <div style={{ fontSize: '10.5px', opacity: 0.85 }}>
                                        {en.bundleNumber ? `Bundle: ${en.bundleNumber} · ` : ''}
                                        {en.userType ? `${en.userType} · ` : ''}
                                        {en.importType ? `${en.importType} · ` : ''}
                                        {en.userName ? `By: ${en.userName} · ` : ''}
                                        {en.importedOn || en.adecName || ''}
                                      </div>
                                    </div>
                                  ))}
                                </div>
                              )}
                            </div>
                          ))}
                        </div>
                      </div>
                    ))}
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
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>Seat Number</th>
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>Faculty</th>
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>Terms</th>
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>Courses</th>
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)' }}>Aggregated Selected Courses (All Terms)</th>
                  <th style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)', textAlign: 'right' }}>Action</th>
                </tr>
              </thead>
              <tbody>
                {pagedStudents.map((st) => {
                  const isSelected = selectedKeySet.has(st.studentKey);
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
                        {st.prn || '-'}
                      </td>
                      <td style={{ padding: '11px 14px', borderBottom: '1px solid var(--line)', fontWeight: 600 }}>
                        {st.seatNumbers.join(', ') || '-'}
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
                  Bulk Add / Paste Student Course Records to Supabase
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
                      <Cloud size={14} /> Save {parsedPastePreview.length} Rows to Supabase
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
                    <Cloud size={14} /> Save Entry to Supabase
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
              gap: '12px'
            }}>
              <div>
                <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 800 }}>
                  Student Course History — PRN: {selectedStudent.prn || 'N/A'} | Seat No: {selectedStudent.seatNumbers.join(', ') || 'N/A'}
                </h3>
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

            <div style={{ padding: '18px 20px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '16px', flex: 1 }}>
              {selectedStudent.termsBreakdown.map((term) => (
                <div key={term.programTermName} style={{ border: '1px solid var(--line)', borderRadius: '12px', overflow: 'hidden' }}>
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
                    <span>{term.programTermName}</span>
                    <span style={{ fontSize: '11.5px', color: 'var(--accent-glow, var(--accent))' }}>
                      {term.courses.length} Courses
                    </span>
                  </div>
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px', textAlign: 'left' }}>
                      <thead>
                        <tr style={{ backgroundColor: 'var(--surface-subtle, var(--bg))' }}>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Course Code</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Course Name</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Sec</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Bundle</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Method / Type</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Marks</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Max</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>Remark</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>User &amp; Import Info</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)' }}>ADEC Name</th>
                          <th style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)', textAlign: 'right' }}>Del</th>
                        </tr>
                      </thead>
                      <tbody>
                        {term.courses.flatMap((course) =>
                          course.entries.map((en, idx) => (
                            <tr key={`${course.courseKey}_${idx}`}>
                              <td style={{ padding: '8px 10px', borderBottom: '1px solid var(--line)', fontFamily: 'monospace', fontWeight: 700 }}>
                                {en.courseCode}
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
                                  title="Delete this entry from Supabase"
                                >
                                  <Trash2 size={13} />
                                </button>
                              </td>
                            </tr>
                          ))
                        )}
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
              flexWrap: 'wrap'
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
                <Trash2 size={14} /> Delete Entire Student from Supabase
              </button>

              <div style={{ display: 'flex', gap: '8px' }}>
                <button
                  type="button"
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
                  <Download size={14} /> Export This Student (.xlsx)
                </button>
                <button type="button" style={styles.primaryBtn} onClick={() => setSelectedStudentKey(null)}>
                  Close
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Supabase Dedicated Table SQL Setup Modal */}
      {showSqlModal && (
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
          onClick={() => setShowSqlModal(false)}
        >
          <div
            style={{
              backgroundColor: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '16px',
              width: '760px',
              maxWidth: '95vw',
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
              alignItems: 'center'
            }}>
              <div>
                <h3 style={{ margin: 0, fontSize: '15.5px', fontWeight: 800 }}>
                  Supabase Storage Status: {syncSource === 'supabase_table' ? 'Dedicated Table Connected' : 'Configs Backup Active'}
                </h3>
                <p style={{ margin: '2px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                  Run this SQL once in Supabase Dashboard → SQL Editor to enable the indexed <code>student_course_selections</code> table.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowSqlModal(false)}
                style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '4px' }}
              >
                <X size={18} />
              </button>
            </div>

            <div style={{ padding: '16px 20px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '12px' }}>
              <textarea
                readOnly
                rows={14}
                value={STUDENT_COURSE_SQL_SETUP}
                style={{ ...styles.input, width: '100%', fontFamily: 'monospace', fontSize: '11.5px' }}
              />
            </div>

            <div style={{
              padding: '12px 20px',
              borderTop: '1px solid var(--line)',
              backgroundColor: 'var(--surface-subtle, var(--bg))',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              gap: '8px'
            }}>
              <button type="button" style={styles.btn} onClick={handleCopySql}>
                {sqlCopied ? <Check size={14} color="#059669" /> : <Copy size={14} />}
                {sqlCopied ? 'Copied SQL!' : 'Copy SQL'}
              </button>
              <div style={{ display: 'flex', gap: '8px' }}>
                <button
                  type="button"
                  style={styles.btn}
                  onClick={async () => {
                    setShowSqlModal(false);
                    await loadSavedEntries(true);
                  }}
                >
                  <RefreshCw size={13} /> Re-Check Connection
                </button>
                <button type="button" style={styles.primaryBtn} onClick={() => setShowSqlModal(false)}>
                  Done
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
              gap: '12px'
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
              gap: '12px'
            }}>
              <div>
                <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 800 }}>
                  Saved Uploaded Sheets / Files in Database ({sourceFileStats.length})
                </h3>
                <p style={{ margin: '2px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                  View every uploaded Excel/CSV/ZIP sheet stored in Supabase, filter by sheet, or select multiple sheets for bulk deletion.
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
              <div style={{ position: 'relative', flex: '1 1 240px' }}>
                <Search size={14} style={{ position: 'absolute', left: '10px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                <input
                  type="text"
                  value={sheetModalSearch}
                  onChange={(e) => setSheetModalSearch(e.target.value)}
                  placeholder="Search uploaded sheet or file name..."
                  style={{ ...styles.input, width: '100%', paddingLeft: '32px' }}
                />
              </div>

              <button
                type="button"
                style={styles.btn}
                onClick={() => {
                  const visibleNames = sourceFileStats
                    .filter((s) => !sheetModalSearch.trim() || s.name.toLowerCase().includes(sheetModalSearch.trim().toLowerCase()))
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
              {sourceFileStats
                .filter((sf) => {
                  const q = sheetModalSearch.trim().toLowerCase();
                  if (!q) return true;
                  return sf.name.toLowerCase().includes(q) || sf.termsSample.some((t) => t.toLowerCase().includes(q));
                })
                .map((sf) => {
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
                      <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flex: '1 1 340px' }}>
                        <button
                          type="button"
                          onClick={() =>
                            setSelectedSheetsForDelete((prev) =>
                              prev.includes(sf.name) ? prev.filter((x) => x !== sf.name) : [...prev, sf.name]
                            )
                          }
                          style={{ background: 'none', border: 'none', padding: 0, cursor: 'pointer', display: 'flex', color: checked ? 'var(--accent)' : 'var(--muted)' }}
                        >
                          {checked ? <CheckSquare size={17} /> : <Square size={17} />}
                        </button>
                        <div>
                          <div style={{ fontSize: '13px', fontWeight: 700, color: 'var(--ink)' }}>
                            {sf.name}
                          </div>
                          <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '2px' }}>
                            <strong>{sf.studentCount.toLocaleString()}</strong> students &bull;{' '}
                            <strong>{sf.count.toLocaleString()}</strong> course rows &bull;{' '}
                            <strong>{sf.termCount}</strong> programme term(s)
                            {sf.termsSample.length > 0 ? ` (${sf.termsSample.join(', ')})` : ''}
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
    </div>
  );
};

export default StudentCourseAggregatorPage;
