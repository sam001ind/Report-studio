import { useState, useMemo, useRef, useEffect, useCallback } from 'react';
import { Link, useSearchParams } from 'react-router-dom';
import ThemeToggle from '../components/ThemeToggle';
import * as XLSX from 'xlsx';
import {
  ArrowLeft,
  Search,
  Plus,
  Trash2,
  Edit2,
  Check,
  RotateCcw,
  Upload,
  Download,
  AlertCircle,
  CheckCircle2,
  Tag,
  Users,
  Heart,
  Globe,
  MapPin,
  GraduationCap,
  BookOpen,
  Building2,
  Database,
  FileSpreadsheet,
  HelpCircle,
  X,
  Columns2,
  Table,
  Copy,
  CheckCheck,
  Zap,
  ExternalLink,
  ShieldAlert,
  Mail,
  UserCheck,
  SlidersHorizontal
} from 'lucide-react';
import FyugpRulesEditor from '../components/FyugpRulesEditor';
import {
  LOOKUP_TAB_CONFIG,
  DEFAULT_LOOKUP_DATA,
  MAX_PROGRAM_TERMS,
  extractPortalProgramName,
  extractAdmissionYear,
  getProgramIdentityKey,
  parseProgramTermMetadata,
  suggestNextProgramTerm,
  normalizeProgramEntry,
  loadSavedLookups,
  loadEncryptedLookups,
  saveLookupsToStorage,
  parseUploadedLookupSpreadsheet,
  buildLookupMaps,
  normalizeLookupKey
} from '../data/admissionLookups';
import {
  USER_DETAILS_HEADERS,
  saveUserDetailsToStorage,
  parseUserDetailsFromAoA,
  fetchUserDetailsFromSupabase,
  syncUserDetailsToSupabase,
  dedupeUserDetails,
  findDuplicateUserDetail
} from '../data/userDetailsData';
import { supabase } from '../supabaseClient';
import { useAuth } from '../context/AuthContext';
import {
  fetchCollegeEmailsFromSupabase,
  saveCollegeEmailsToStorage,
  syncCollegeEmailsToSupabase,
  dedupeCollegeEmails,
  findDuplicateCollegeEmail
} from '../utils/venueEmailHelpers';
import { resolveCollegeEmail } from '../utils/confisectionHelpers';
import {
  downloadGuidedExcelTemplate,
  buildMasterLookupTemplateSpec,
  buildLookupTabTemplateSpec
} from '../utils/excelTemplateBuilder';
import {
  loadSubjectIdentifications,
  saveSubjectIdentifications,
  resetSubjectIdentifications,
  findDuplicateSubjectCode,
  mergeSubjectIdentifications,
  parseSubjectIdentificationsFromAoA,
  normalizeSubjectCode,
  SUBJECT_IDENTIFICATION_TEMPLATE_SPEC
} from '../data/subjectIdentificationData';
import { confirmDialog } from '../components/ui/feedback';

const TAB_ICONS = {
  program: BookOpen,
  college: Building2,
  category: Tag,
  caste: Users,
  religion: Heart,
  country: Globe,
  state: MapPin,
  qualification: GraduationCap,
  stream: FileSpreadsheet
};

export default function MasterLookupDefinitionPage() {
  const { user, vaultReady } = useAuth() || {};
  const [searchParams] = useSearchParams();
  const initialViewParam = searchParams.get('tab');
  const [lookups, setLookups] = useState(() => loadSavedLookups());
  const [activeTab, setActiveTab] = useState('program');
  const [viewMode, setViewMode] = useState(() =>
    ['split', 'email_directory', 'user_details', 'subject_codes', 'tabbed'].includes(initialViewParam)
      ? initialViewParam
      : 'split'
  );
  const [searchQuery, setSearchQuery] = useState('');
  const [pageSize, setPageSize] = useState(25);
  const [page, setPage] = useState(0);
  const [statusAlert, setStatusAlert] = useState(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [showGuideModal, setShowGuideModal] = useState(false);
  const [showResetConfirmModal, setShowResetConfirmModal] = useState(false);
  const [copiedKey, setCopiedKey] = useState(null);

  // Subject Identification Master (DSC/DSE 3-letter Subject Code -> Subject Name for FYUGP Major/Minor)
  const [subjectList, setSubjectList] = useState(() => loadSubjectIdentifications());
  const [subjectSearch, setSubjectSearch] = useState('');
  const [newSubjectForm, setNewSubjectForm] = useState({ code: '', name: '', faculty: '' });
  const [editingSubjectCode, setEditingSubjectCode] = useState(null);
  const [editingSubjectForm, setEditingSubjectForm] = useState({ code: '', name: '', faculty: '' });
  const [confirmResetSubjects, setConfirmResetSubjects] = useState(false);
  const subjectFileInputRef = useRef(null);

  const filteredSubjects = useMemo(() => {
    const q = subjectSearch.trim().toLowerCase();
    if (!q) return subjectList;
    return subjectList.filter(
      (s) =>
        s.code.toLowerCase().includes(q) ||
        s.name.toLowerCase().includes(q) ||
        (s.faculty || '').toLowerCase().includes(q)
    );
  }, [subjectList, subjectSearch]);

  const handleAddSubject = (e) => {
    e.preventDefault();
    const code = normalizeSubjectCode(newSubjectForm.code);
    const name = String(newSubjectForm.name || '').trim();
    const faculty = String(newSubjectForm.faculty || '').trim();
    if (!code || !name) {
      setStatusAlert({ type: 'error', text: 'Please enter both Subject Code (e.g. BOT) and Subject Name (e.g. Botany).' });
      return;
    }
    const dup = findDuplicateSubjectCode(subjectList, code);
    if (dup) {
      setStatusAlert({ type: 'error', text: `Duplicate Subject Code "${code}" already exists (${dup.name}). Edit the existing row instead.` });
      return;
    }
    const saved = saveSubjectIdentifications([...subjectList, { code, name, faculty }]);
    setSubjectList(saved);
    setNewSubjectForm({ code: '', name: '', faculty: '' });
    setStatusAlert({ type: 'success', text: `Added Subject Identification "${code} - ${name}". Student Course Aggregator will use it immediately.` });
  };

  const handleStartEditSubject = (item) => {
    setEditingSubjectCode(item.code);
    setEditingSubjectForm({ code: item.code, name: item.name, faculty: item.faculty || '' });
  };

  const handleSaveEditSubject = (origCode) => {
    const code = normalizeSubjectCode(editingSubjectForm.code);
    const name = String(editingSubjectForm.name || '').trim();
    const faculty = String(editingSubjectForm.faculty || '').trim();
    if (!code || !name) {
      setStatusAlert({ type: 'error', text: 'Subject Code and Subject Name cannot be empty.' });
      return;
    }
    const dup = findDuplicateSubjectCode(subjectList, code, origCode);
    if (dup) {
      setStatusAlert({ type: 'error', text: `Cannot rename to "${code}" because it already exists (${dup.name}).` });
      return;
    }
    const next = subjectList.map((s) => (s.code === origCode ? { code, name, faculty } : s));
    const saved = saveSubjectIdentifications(next);
    setSubjectList(saved);
    setEditingSubjectCode(null);
    setStatusAlert({ type: 'success', text: `Updated Subject Identification "${code} - ${name}".` });
  };

  const handleDeleteSubject = (code) => {
    const next = subjectList.filter((s) => s.code !== code);
    const saved = saveSubjectIdentifications(next);
    setSubjectList(saved);
    setStatusAlert({ type: 'success', text: `Removed Subject Code "${code}".` });
  };

  const handleImportSubjectsFile = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setIsProcessing(true);
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const sheetName = wb.SheetNames.find((n) => n !== 'Instructions_Guide') || wb.SheetNames[0];
      const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '' });
      const parsed = parseSubjectIdentificationsFromAoA(aoa);
      if (parsed.length === 0) {
        setStatusAlert({ type: 'error', text: 'No valid Subject Code / Subject Name rows found in uploaded file.' });
      } else {
        const merged = mergeSubjectIdentifications(subjectList, parsed);
        const saved = saveSubjectIdentifications(merged.records);
        setSubjectList(saved);
        setStatusAlert({
          type: 'success',
          text: `Imported Subject Identifications: added ${merged.added}, updated ${merged.updated}, unchanged ${merged.unchanged}. Total: ${saved.length} subjects.`
        });
      }
    } catch (err) {
      setStatusAlert({ type: 'error', text: err?.message || 'Failed reading Subject Identification Excel file.' });
    } finally {
      setIsProcessing(false);
      if (subjectFileInputRef.current) subjectFileInputRef.current.value = '';
    }
  };

  const handleExportSubjectsExcel = () => {
    const rows = subjectList.map((s) => ({
      'Subject Code': s.code,
      'Subject Name': s.name,
      'Faculty / Stream': s.faculty || ''
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    ws['!cols'] = [{ wch: 16 }, { wch: 42 }, { wch: 24 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Subject_Identification');
    XLSX.writeFile(wb, `Kannur_Subject_Identification_Master_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const handleResetSubjects = () => {
    const restored = resetSubjectIdentifications();
    setSubjectList(restored);
    setConfirmResetSubjects(false);
    setStatusAlert({ type: 'success', text: `Restored ${restored.length} default Kannur University Subject Identifications.` });
  };

  // College Email Directory (fetched after login from Supabase; cached strictly with AES-256-GCM)
  const [emailDirectory, setEmailDirectory] = useState([]);

  useEffect(() => {
    let active = true;
    if (!user?.id || !vaultReady) return () => { active = false; };
    fetchCollegeEmailsFromSupabase(supabase, user.id).then(({ records }) => {
      if (active && Array.isArray(records) && records.length > 0) {
        setEmailDirectory(records);
      }
    });
    return () => { active = false; };
  }, [user?.id, vaultReady]);

  const saveCollegeEmailDirectory = useCallback((updatedList) => {
    setEmailDirectory(updatedList);
    saveCollegeEmailsToStorage(updatedList);
    syncCollegeEmailsToSupabase(supabase, updatedList, user?.id).catch(() => {});
  }, [user?.id]);

  // Email Directory UI State
  const [emailSearch, setEmailSearch] = useState('');
  const [emailFilter, setEmailFilter] = useState('all'); // 'all' | 'govt' | 'dept' | 'gmail'
  const [emailPage, setEmailPage] = useState(0);
  const [emailPageSize] = useState(25);
  const [showEmailModal, setShowEmailModal] = useState(false); // false | 'add' | 'edit'
  const [emailForm, setEmailForm] = useState({ code: '', name: '', email: '' });
  const [editingEmailIdx, setEditingEmailIdx] = useState(null);

  // User Details Directory (fetched on demand after login from Supabase; cached strictly with AES-256-GCM)
  const [userDetails, setUserDetails] = useState([]);
  const [userDetailsLoading, setUserDetailsLoading] = useState(false);

  useEffect(() => {
    let active = true;
    if (!user?.id || !vaultReady) return () => { active = false; };
    setUserDetailsLoading(true);
    fetchUserDetailsFromSupabase(supabase, user.id)
      .then(({ records }) => {
        if (active && Array.isArray(records) && records.length > 0) {
          setUserDetails(records);
        }
      })
      .finally(() => {
        if (active) setUserDetailsLoading(false);
      });
    return () => { active = false; };
  }, [user?.id, vaultReady]);

  const saveUserDetailsDirectory = useCallback((updatedList) => {
    setUserDetails(updatedList);
    saveUserDetailsToStorage(updatedList);
    syncUserDetailsToSupabase(supabase, updatedList, user?.id).then((res) => {
      if (!res.ok) {
        console.warn('Supabase user details sync note:', res.error);
      }
    });
  }, [user?.id]);

  const [userSearch, setUserSearch] = useState('');
  const [userDistrictFilter, setUserDistrictFilter] = useState('all'); // 'all' | 'Kannur' | 'Kasaragod' | 'Wayanad' | 'has_faculty_index'
  const [userPage, setUserPage] = useState(0);
  const [userPageSize] = useState(25);
  const [showUserModal, setShowUserModal] = useState(false); // false | 'add' | 'edit'
  const [userForm, setUserForm] = useState({
    collegeCode: '',
    collegeName: '',
    collegeDistrict: '',
    name: '',
    mobile: '',
    email: '',
    facultyIndex: ''
  });
  const [editingUserIdx, setEditingUserIdx] = useState(null);

  // Sorting state: { column: 'name' | 'id' | 'code' | 'workflowId' | ..., direction: 'asc' | 'desc' }
  const [sortConfig, setSortConfig] = useState({ column: null, direction: 'asc' });

  // Quick Filter Chip (e.g. for Programme: 'all' | 'fyimp' | 'pg' | 'ug')
  const [filterChip, setFilterChip] = useState('all');

  // Multi-row Selection
  const [selectedRowKeys, setSelectedRowKeys] = useState(new Set());

  // Live String Resolver Simulator state
  const [showResolver, setShowResolver] = useState(true);
  const [resolverInput, setResolverInput] = useState('');

  // Side-by-Side Dual View independent searches
  const [progSearch, setProgSearch] = useState('');
  const [clgSearch, setClgSearch] = useState('');
  const [progPage, setProgPage] = useState(0);
  const [clgPage, setClgPage] = useState(0);
  const dualPageSize = 15;

  // Simple lookup add state
  const [newName, setNewName] = useState('');
  const [newId, setNewId] = useState('');

  // Programme Add/Edit Modal State (supports Admission Year + Portal Name + 1..10 Terms)
  const [progModalState, setProgModalState] = useState(null); // null | { mode: 'add' | 'edit', editIndex: number | null }
  const [progForm, setProgForm] = useState({
    pgmName: '',
    admissionYear: '2025',
    code: '',
    workflowId: '',
    portalProgramName: '',
    termDetails: [{ year: 'Year I', term: 'SEMESTER I', name: '' }]
  });
  const [expandedProgKey, setExpandedProgKey] = useState(null);
  const [progYearFilter, setProgYearFilter] = useState('all');

  // College add state
  const [newClgId, setNewClgId] = useState('');
  const [newClgCode, setNewClgCode] = useState('');
  const [newClgName, setNewClgName] = useState('');
  const [newClgRef, setNewClgRef] = useState('');

  // Add Form Expansion Toggle
  const [isAddFormOpen, setIsAddFormOpen] = useState(false);

  // Inline edit state
  const [editingIdx, setEditingIdx] = useState(null);
  const [editingTargetTab, setEditingTargetTab] = useState(null);
  const [editName, setEditName] = useState('');
  const [editId, setEditId] = useState('');
  const [editClgId, setEditClgId] = useState('');
  const [editClgCode, setEditClgCode] = useState('');
  const [editClgName, setEditClgName] = useState('');
  const [editClgRef, setEditClgRef] = useState('');

  const fileInputRef = useRef(null);

  // Hydrate encrypted lookup overrides when session vault is unlocked
  useEffect(() => {
    let active = true;
    if (!vaultReady) {
      setLookups(loadSavedLookups());
      return;
    }
    loadEncryptedLookups().then((saved) => {
      if (active && saved) setLookups(saved);
    });
    return () => { active = false; };
  }, [vaultReady]);

  // Sync state changes to encrypted storage
  const updateLookups = useCallback((newLookups) => {
    setLookups(newLookups);
    saveLookupsToStorage(newLookups);
    setSelectedRowKeys(new Set());
  }, []);

  const currentTabConfig = useMemo(() => {
    return LOOKUP_TAB_CONFIG.find(t => t.key === activeTab) || LOOKUP_TAB_CONFIG[0];
  }, [activeTab]);

  const currentList = useMemo(() => {
    return (lookups && Array.isArray(lookups[activeTab])) ? lookups[activeTab] : [];
  }, [lookups, activeTab]);

  const totalEntriesCount = useMemo(() => {
    if (!lookups) return 0;
    return Object.values(lookups).reduce((sum, list) => sum + (Array.isArray(list) ? list.length : 0), 0);
  }, [lookups]);

  // Copy helper
  const handleCopy = (text, key) => {
    if (!text) return;
    navigator.clipboard?.writeText(String(text));
    setCopiedKey(key);
    setTimeout(() => {
      setCopiedKey(null);
    }, 1800);
  };

  // Live Resolver Engine
  const resolvedResult = useMemo(() => {
    const q = resolverInput.trim();
    if (!q) return null;
    const norm = normalizeLookupKey(q);
    const maps = buildLookupMaps(lookups);

    // Check direct College Email Directory match
    const emailEntry = emailDirectory.find(e => 
      (e.code || '').toLowerCase() === q.toLowerCase() ||
      (e.email || '').toLowerCase() === q.toLowerCase() ||
      (e.name || '').toLowerCase() === q.toLowerCase() ||
      norm === normalizeLookupKey(e.name)
    );
    if (emailEntry) {
      return {
        entity: 'College Email',
        tabKey: 'email_directory',
        matchType: 'Verified College Email Match',
        title: emailEntry.name,
        code: emailEntry.code,
        id: emailEntry.email,
        officialEmail: emailEntry.email,
        detail: `Official Email: ${emailEntry.email}`,
        confidence: 'Verified (Directory)',
        color: '#0284c7',
        bgColor: 'rgba(2, 132, 199, 0.1)'
      };
    }

    // 1. Program exact / normalized
    if (maps.programByName[norm] || maps.programByName[q.toLowerCase()]) {
      const p = maps.programByName[norm] || maps.programByName[q.toLowerCase()];
      const td = (p.termDetails || []).find(d => d.name.toLowerCase() === String(p.name || '').toLowerCase()) || p.termDetails?.[0];
      return {
        entity: 'Programme',
        tabKey: 'program',
        matchType: 'Official Reference Match',
        title: `${p.pgmName || p.portalProgramName || p.name}${p.admissionYear ? ` (${p.admissionYear})` : ''}`,
        code: p.code,
        id: p.workflowId,
        detail: `${p.admissionYear ? `Admission Year: ${p.admissionYear} | ` : ''}Our Portal: ${p.portalProgramName || extractPortalProgramName(p.name)}${td?.year || td?.term ? ` | ${[td.year, td.term].filter(Boolean).join(' • ')}` : ''} | Term Name: ${p.name} (${(p.termDetails || p.terms || []).length || 1} total)`,
        confidence: 'High (Exact)',
        color: '#059669',
        bgColor: 'rgba(5, 150, 105, 0.1)'
      };
    }
    if (maps.programByCode[q.toLowerCase()] || maps.programByCode[q]) {
      const p = maps.programByCode[q.toLowerCase()] || maps.programByCode[q];
      const td = p.termDetails?.[0];
      return {
        entity: 'Programme',
        tabKey: 'program',
        matchType: 'Program Code Match',
        title: `${p.pgmName}${p.admissionYear ? ` (${p.admissionYear})` : ''}`,
        code: p.code,
        id: p.workflowId,
        detail: `${p.admissionYear ? `Admission Year: ${p.admissionYear} | ` : ''}Our Portal: ${p.portalProgramName || extractPortalProgramName(p.name)}${td?.year || td?.term ? ` | ${[td.year, td.term].filter(Boolean).join(' • ')}` : ''} | Term Name: ${p.name} (${(p.termDetails || p.terms || []).length || 1} total)`,
        confidence: 'High (Code)',
        color: '#059669',
        bgColor: 'rgba(5, 150, 105, 0.1)'
      };
    }

    // 2. College exact / normalized
    if (maps.collegeByName[norm] || maps.collegeByName[q.toLowerCase()]) {
      const c = maps.collegeByName[norm] || maps.collegeByName[q.toLowerCase()];
      const resolvedEmail = resolveCollegeEmail(c.code, c.name || c.clgRef, emailDirectory);
      return {
        entity: 'College',
        tabKey: 'college',
        matchType: 'College / Campus Match',
        title: c.name,
        code: c.code,
        id: c.id,
        detail: c.clgRef,
        officialEmail: resolvedEmail,
        confidence: 'High (Exact)',
        color: '#4f46e5',
        bgColor: 'rgba(79, 70, 229, 0.1)'
      };
    }
    if (maps.collegeByCode[q] || maps.collegeById[q]) {
      const c = maps.collegeByCode[q] || maps.collegeById[q];
      const resolvedEmail = resolveCollegeEmail(c.code, c.name || c.clgRef, emailDirectory);
      return {
        entity: 'College',
        tabKey: 'college',
        matchType: 'College Code / ID Match',
        title: c.name,
        code: c.code,
        id: c.id,
        detail: c.clgRef,
        officialEmail: resolvedEmail,
        confidence: 'High (ID)',
        color: '#4f46e5',
        bgColor: 'rgba(79, 70, 229, 0.1)'
      };
    }

    // 3. State
    if (maps.stateByName[norm] || maps.stateByName[q.toLowerCase()]) {
      const s = maps.stateByName[norm] || maps.stateByName[q.toLowerCase()];
      return {
        entity: 'State',
        tabKey: 'state',
        matchType: 'State Master Match',
        title: s.name,
        id: s.id,
        detail: `corrStateId: ${s.id}`,
        confidence: 'High (State ID)',
        color: '#0284c7',
        bgColor: 'rgba(2, 132, 199, 0.1)'
      };
    }

    // 4. Caste
    if (maps.casteByName[norm] || maps.casteByName[q.toLowerCase()]) {
      const c = maps.casteByName[norm] || maps.casteByName[q.toLowerCase()];
      return {
        entity: 'Caste',
        tabKey: 'caste',
        matchType: 'Caste Master Match',
        title: c.name,
        id: c.id,
        detail: `Caste Reservation ID: ${c.id}`,
        confidence: 'High (Reservation ID)',
        color: '#d97706',
        bgColor: 'rgba(217, 119, 6, 0.1)'
      };
    }

    // 5. Category
    if (maps.categoryByName[norm] || maps.categoryByName[q.toLowerCase()]) {
      const cat = maps.categoryByName[norm] || maps.categoryByName[q.toLowerCase()];
      return {
        entity: 'Category',
        tabKey: 'category',
        matchType: 'Category Master Match',
        title: cat.name,
        id: cat.id,
        detail: `Category ID: ${cat.id}`,
        confidence: 'High (Category)',
        color: '#e11d48',
        bgColor: 'rgba(225, 29, 72, 0.1)'
      };
    }

    // 6. Religion
    if (maps.religionByName[norm] || maps.religionByName[q.toLowerCase()]) {
      const r = maps.religionByName[norm] || maps.religionByName[q.toLowerCase()];
      return {
        entity: 'Religion',
        tabKey: 'religion',
        matchType: 'Religion Match',
        title: r.name,
        id: r.id,
        detail: `Religion ID: ${r.id}`,
        confidence: 'High',
        color: '#9333ea',
        bgColor: 'rgba(147, 51, 234, 0.1)'
      };
    }

    // 7. Qualification
    if (maps.qualificationByName[norm] || maps.qualificationByName[q.toLowerCase()]) {
      const qu = maps.qualificationByName[norm] || maps.qualificationByName[q.toLowerCase()];
      return {
        entity: 'Qualification',
        tabKey: 'qualification',
        matchType: 'Examination Board Match',
        title: qu.name,
        id: qu.id,
        detail: `Faculty ID: ${qu.id}`,
        confidence: 'High',
        color: '#0d9488',
        bgColor: 'rgba(13, 148, 136, 0.1)'
      };
    }

    // 8. Stream
    if (maps.streamByName[norm] || maps.streamByName[q.toLowerCase()]) {
      const st = maps.streamByName[norm] || maps.streamByName[q.toLowerCase()];
      return {
        entity: 'Stream',
        tabKey: 'stream',
        matchType: 'Stream Specialization Match',
        title: st.name,
        id: st.id,
        detail: `Specialization ID: ${st.id}`,
        confidence: 'High',
        color: '#2563eb',
        bgColor: 'rgba(37, 99, 235, 0.1)'
      };
    }

    // 9. Exact User Details match (Faculty Index, Mobile, Email, or Name)
    const qLower = q.toLowerCase();
    const userMatch = userDetails.find(u =>
      (u.facultyIndex && u.facultyIndex.toLowerCase() === qLower) ||
      (u.mobile && u.mobile === q) ||
      (u.email && u.email.toLowerCase() === qLower) ||
      (u.name && u.name.toLowerCase() === qLower)
    );
    if (userMatch) {
      return {
        entity: 'User Detail',
        tabKey: 'user_details',
        matchType: userMatch.facultyIndex?.toLowerCase() === qLower ? 'Exact Faculty Index Match' : 'Exact User Record Match',
        title: userMatch.name || userMatch.email,
        code: userMatch.collegeCode || '-',
        id: userMatch.facultyIndex || userMatch.mobile || '-',
        detail: `${userMatch.collegeName}${userMatch.collegeDistrict ? ` (${userMatch.collegeDistrict})` : ''}${userMatch.email ? ` • ${userMatch.email}` : ''}${userMatch.mobile ? ` • ${userMatch.mobile}` : ''}`,
        confidence: 'Exact (100%)',
        color: '#7c3aed',
        bgColor: 'rgba(124, 58, 237, 0.1)'
      };
    }

    // 10. Fuzzy Keyword fallbacks
    for (const p of (lookups.program || [])) {
      if ((p.pgmName || '').toLowerCase().includes(q.toLowerCase()) || (p.name || '').toLowerCase().includes(q.toLowerCase())) {
        return {
          entity: 'Programme',
          tabKey: 'program',
          matchType: 'Fuzzy Keyword Match',
          title: p.pgmName,
          code: p.code,
          id: p.workflowId,
          detail: p.name,
          confidence: 'Medium (Keyword)',
          color: '#059669',
          bgColor: 'rgba(5, 150, 105, 0.1)'
        };
      }
    }

    for (const c of (lookups.college || [])) {
      if ((c.name || '').toLowerCase().includes(q.toLowerCase()) || (c.clgRef || '').toLowerCase().includes(q.toLowerCase())) {
        return {
          entity: 'College',
          tabKey: 'college',
          matchType: 'Fuzzy Keyword Match',
          title: c.name,
          code: c.code,
          id: c.id,
          detail: c.clgRef,
          confidence: 'Medium (Keyword)',
          color: '#4f46e5',
          bgColor: 'rgba(79, 70, 229, 0.1)'
        };
      }
    }

    return {
      entity: 'Unmapped',
      tabKey: null,
      matchType: 'No Master Match Found',
      title: q,
      id: 'N/A',
      detail: 'This string will use default fallback during admission import.',
      confidence: 'None',
      color: 'var(--muted)',
      bgColor: 'var(--bg)'
    };
  }, [resolverInput, lookups, emailDirectory, userDetails]);

  // Handle Tab Switch
  const handleTabChange = (newTab) => {
    setActiveTab(newTab);
    setSearchQuery('');
    setEditingIdx(null);
    setPage(0);
    setSortConfig({ column: null, direction: 'asc' });
    setFilterChip('all');
    setSelectedRowKeys(new Set());
    setNewName('');
    setNewId('');
    setNewClgId('');
    setNewClgCode('');
    setNewClgName('');
    setNewClgRef('');
    setIsAddFormOpen(false);
    setStatusAlert(null);
  };

  // Filtered and Sorted list for active tab
  const filteredList = useMemo(() => {
    let list = currentList;
    const q = searchQuery.trim().toLowerCase();

    // 1. Quick Chip & Admission Year Filtering
    if (activeTab === 'program') {
      if (filterChip === 'fyimp') {
        list = list.filter(p => (p.name || '').includes('FYIMP') || (p.code || '').startsWith('PF'));
      } else if (filterChip === 'regular') {
        list = list.filter(p => !(p.name || '').includes('FYIMP'));
      }
      if (progYearFilter !== 'all') {
        list = list.filter(p => normalizeProgramEntry(p).admissionYear === progYearFilter);
      }
    } else if (activeTab === 'college') {
      if (filterChip === 'dept') {
        list = list.filter(c => (c.name || '').toLowerCase().includes('department'));
      } else if (filterChip === 'campus') {
        list = list.filter(c => (c.name || '').toLowerCase().includes('campus') || (c.clgRef || '').toLowerCase().includes('campus'));
      }
    } else if (activeTab === 'caste') {
      if (filterChip === 'sebc') {
        list = list.filter(c => Number(c.id) >= 300 || Number(c.id) <= 200);
      } else if (filterChip === 'sc') {
        list = list.filter(c => Number(c.id) >= 220 && Number(c.id) <= 250);
      }
    }

    // 2. Search Query Filtering
    if (q) {
      if (activeTab === 'program') {
        list = list.filter(item => {
          const norm = normalizeProgramEntry(item);
          const ref = String(norm.pgmName || '').toLowerCase();
          const admYr = String(norm.admissionYear || '').toLowerCase();
          const portal = String(norm.portalProgramName || '').toLowerCase();
          const code = String(norm.code || '').toLowerCase();
          const wf = String(norm.workflowId || '').toLowerCase();
          const name = String(norm.name || '').toLowerCase();
          const termsMatch = norm.terms.some(t => String(t || '').toLowerCase().includes(q));
          return ref.includes(q) || admYr.includes(q) || portal.includes(q) || code.includes(q) || wf.includes(q) || name.includes(q) || termsMatch;
        });
      } else if (activeTab === 'college') {
        list = list.filter(item => {
          const id = String(item.id || '').toLowerCase();
          const code = String(item.code || '').toLowerCase();
          const name = String(item.name || '').toLowerCase();
          const ref = String(item.clgRef || '').toLowerCase();
          return id.includes(q) || code.includes(q) || name.includes(q) || ref.includes(q);
        });
      } else {
        list = list.filter(item => {
          const n = String(item.name || '').toLowerCase();
          const id = String(item.id || '').toLowerCase();
          return n.includes(q) || id.includes(q);
        });
      }
    }

    // 3. Sorting
    if (sortConfig.column) {
      const col = sortConfig.column;
      const factor = sortConfig.direction === 'asc' ? 1 : -1;
      list = [...list].sort((a, b) => {
        let va = a[col] ?? '';
        let vb = b[col] ?? '';
        if (!isNaN(Number(va)) && !isNaN(Number(vb)) && va !== '' && vb !== '') {
          return (Number(va) - Number(vb)) * factor;
        }
        return String(va).localeCompare(String(vb)) * factor;
      });
    }

    return list;
  }, [currentList, searchQuery, activeTab, filterChip, progYearFilter, sortConfig]);

  const paginatedList = useMemo(() => {
    if (pageSize === 0) return filteredList;
    const start = page * pageSize;
    return filteredList.slice(start, start + pageSize);
  }, [filteredList, page, pageSize]);

  const totalPages = pageSize === 0 ? 1 : Math.ceil(filteredList.length / pageSize) || 1;

  const admissionYearsList = useMemo(() => {
    const years = new Set();
    for (const p of (lookups.program || [])) {
      const y = normalizeProgramEntry(p).admissionYear;
      if (y) years.add(y);
    }
    return Array.from(years).sort((a, b) => Number(b) - Number(a));
  }, [lookups.program]);

  // Dual View Filtered Lists
  const dualProgList = useMemo(() => {
    const q = progSearch.trim().toLowerCase();
    let list = lookups.program || [];
    if (progYearFilter !== 'all') {
      list = list.filter(p => normalizeProgramEntry(p).admissionYear === progYearFilter);
    }
    if (!q) return list;
    return list.filter(p => {
      const norm = normalizeProgramEntry(p);
      return (
        norm.pgmName.toLowerCase().includes(q) ||
        norm.admissionYear.toLowerCase().includes(q) ||
        norm.portalProgramName.toLowerCase().includes(q) ||
        norm.code.toLowerCase().includes(q) ||
        norm.workflowId.toLowerCase().includes(q) ||
        norm.name.toLowerCase().includes(q) ||
        norm.terms.some(t => String(t || '').toLowerCase().includes(q))
      );
    });
  }, [lookups.program, progSearch, progYearFilter]);

  const dualClgList = useMemo(() => {
    const q = clgSearch.trim().toLowerCase();
    const list = lookups.college || [];
    if (!q) return list;
    return list.filter(c => 
      (c.name || '').toLowerCase().includes(q) ||
      (c.id || '').toLowerCase().includes(q) ||
      (c.code || '').toLowerCase().includes(q) ||
      (c.clgRef || '').toLowerCase().includes(q)
    );
  }, [lookups.college, clgSearch]);

  const dualPaginatedProgs = useMemo(() => {
    return dualProgList.slice(progPage * dualPageSize, (progPage + 1) * dualPageSize);
  }, [dualProgList, progPage]);

  const dualPaginatedColleges = useMemo(() => {
    return dualClgList.slice(clgPage * dualPageSize, (clgPage + 1) * dualPageSize);
  }, [dualClgList, clgPage]);

  // Filtered and Paginated College Email Directory
  const filteredEmailDirectory = useMemo(() => {
    let list = emailDirectory;
    const q = emailSearch.trim().toLowerCase();

    // 1. Quick Filter Pills
    if (emailFilter === 'govt') {
      list = list.filter(e => {
        const code = (e.code || '').toUpperCase();
        const name = (e.name || '').toLowerCase();
        return code.startsWith('G') || name.includes('govt') || name.includes('government');
      });
    } else if (emailFilter === 'dept') {
      list = list.filter(e => (e.email || '').toLowerCase().includes('@kannuruniv.ac.in'));
    } else if (emailFilter === 'gmail') {
      list = list.filter(e => (e.email || '').toLowerCase().includes('@gmail.com'));
    }

    // 2. Search Query
    if (q) {
      list = list.filter(e =>
        (e.code || '').toLowerCase().includes(q) ||
        (e.name || '').toLowerCase().includes(q) ||
        (e.email || '').toLowerCase().includes(q)
      );
    }

    return list;
  }, [emailDirectory, emailFilter, emailSearch]);

  const paginatedEmailDirectory = useMemo(() => {
    if (emailPageSize === 0) return filteredEmailDirectory;
    const start = emailPage * emailPageSize;
    return filteredEmailDirectory.slice(start, start + emailPageSize);
  }, [filteredEmailDirectory, emailPage, emailPageSize]);

  const totalEmailPages = emailPageSize === 0 ? 1 : Math.ceil(filteredEmailDirectory.length / emailPageSize) || 1;

  // Copy All College Emails (semicolon-delimited for Gmail / Outlook BCC)
  const handleCopyAllEmails = () => {
    const validEmails = emailDirectory
      .map(c => (c.email || '').trim())
      .filter(e => e.includes('@'));

    if (validEmails.length === 0) {
      setStatusAlert({ type: 'warning', message: 'No college email addresses found to copy.' });
      return;
    }

    const text = validEmails.join('; ');
    navigator.clipboard?.writeText(text);
    setStatusAlert({
      type: 'success',
      message: `Copied ${validEmails.length} official college email addresses to clipboard (semicolon-separated for Gmail / Outlook BCC).`
    });
  };

  // Export College Email Directory (.xlsx)
  const handleExportCollegeEmailsToExcel = () => {
    try {
      const wb = XLSX.utils.book_new();
      const rows = [
        ['Sl No', 'College Code', 'College / Examination Venue Name', 'Official Email ID', 'Domain', 'Verification Status'],
        ...emailDirectory.map((e, idx) => [
          idx + 1,
          e.code || '',
          e.name || '',
          e.email || '',
          (e.email || '').split('@')[1] || '',
          'Official Kannur University Verified Center'
        ])
      ];
      const ws = XLSX.utils.aoa_to_sheet(rows);
      ws['!cols'] = [
        { wch: 8 }, { wch: 15 }, { wch: 60 }, { wch: 42 }, { wch: 22 }, { wch: 38 }
      ];
      XLSX.utils.book_append_sheet(wb, ws, 'Kannur_College_Emails');
      XLSX.writeFile(wb, 'Kannur_University_College_Email_Directory.xlsx');
      setStatusAlert({
        type: 'success',
        message: `Successfully exported ${emailDirectory.length} verified college email records to Kannur_University_College_Email_Directory.xlsx.`
      });
    } catch (err) {
      console.error('Export college emails error:', err);
      setStatusAlert({
        type: 'error',
        message: `Export failed: ${err.message}`
      });
    }
  };

  // Reload College Email Directory from authenticated Supabase
  const handleResetEmailDirectory = async () => {
    const { records, source } = await fetchCollegeEmailsFromSupabase(supabase, user?.id);
    if (records.length > 0) {
      setEmailDirectory(records);
      saveCollegeEmailsToStorage(records);
      setStatusAlert({
        type: 'success',
        message: `Loaded ${records.length} College Email Directory records from authenticated storage (${source}).`
      });
    } else {
      setStatusAlert({
        type: 'info',
        message: 'No College Email Directory found in Supabase yet. Import your directory Excel to sync securely.'
      });
    }
  };

  // Add / Edit College Email Handlers
  const handleOpenAddEmail = (prefill = {}) => {
    setEmailForm({
      code: prefill.code || '',
      name: prefill.name || '',
      email: prefill.email || ''
    });
    setEditingEmailIdx(null);
    setShowEmailModal('add');
  };

  const handleOpenEditEmail = (item, idx) => {
    setEmailForm({
      code: item.code || '',
      name: item.name || '',
      email: item.email || ''
    });
    setEditingEmailIdx(idx);
    setShowEmailModal('edit');
  };

  const handleSaveEmailForm = (e) => {
    e?.preventDefault();
    const code = emailForm.code.trim().toUpperCase();
    const name = emailForm.name.trim();
    const email = emailForm.email.trim().toLowerCase();

    if (!code || !name || !email) {
      setStatusAlert({
        type: 'warning',
        message: 'Please fill all 3 fields: College Code, College Name, and Official Email ID.'
      });
      return;
    }

    if (!email.includes('@')) {
      setStatusAlert({
        type: 'warning',
        message: 'Please enter a valid email address containing "@".'
      });
      return;
    }

    const dup = findDuplicateCollegeEmail(
      { code, name, email },
      emailDirectory,
      showEmailModal === 'edit' && editingEmailIdx !== null ? editingEmailIdx : -1
    );
    if (dup) {
      setStatusAlert({
        type: 'warning',
        message: `Duplicate blocked: ${dup.reason} already exists in the College Email Directory.`
      });
      return;
    }

    if (showEmailModal === 'add') {
      const updated = [{ code, name, email }, ...emailDirectory];
      saveCollegeEmailDirectory(updated);
      setStatusAlert({
        type: 'success',
        message: `Added "${name}" (${code}) to Kannur University College Email Directory.`
      });
    } else if (showEmailModal === 'edit' && editingEmailIdx !== null) {
      const updated = [...emailDirectory];
      updated[editingEmailIdx] = { code, name, email };
      saveCollegeEmailDirectory(updated);
      setStatusAlert({
        type: 'success',
        message: `Updated email record for "${name}" (${code}).`
      });
    }

    setShowEmailModal(false);
  };

  const handleDeleteEmail = async (idx) => {
    const item = emailDirectory[idx];
    if (!item) return;
    if ((await confirmDialog({ title: 'Delete college email?', message: `Delete "${item.name}" (${item.code}) from the College Email Directory?`, confirmLabel: 'Delete' }))) {
      const updated = emailDirectory.filter((_, i) => i !== idx);
      saveCollegeEmailDirectory(updated);
      setStatusAlert({
        type: 'success',
        message: `Deleted "${item.name}" from College Email Directory.`
      });
    }
  };

  // Filtered and Paginated User Details Directory
  const userDistrictStats = useMemo(() => {
    let kannur = 0, kasaragod = 0, wayanad = 0, withIndex = 0;
    for (let i = 0; i < userDetails.length; i++) {
      const u = userDetails[i];
      const d = (u.collegeDistrict || '').trim().toLowerCase();
      if (d === 'kannur') kannur++;
      else if (d === 'kasaragod' || d === 'kasargod') kasaragod++;
      else if (d === 'wayanad') wayanad++;
      if ((u.facultyIndex || '').trim()) withIndex++;
    }
    return { kannur, kasaragod, wayanad, withIndex };
  }, [userDetails]);

  const filteredUserDetails = useMemo(() => {
    let list = userDetails;
    if (userDistrictFilter === 'Kannur' || userDistrictFilter === 'Kasaragod' || userDistrictFilter === 'Wayanad') {
      const target = userDistrictFilter.toLowerCase();
      list = list.filter(u => (u.collegeDistrict || '').trim().toLowerCase() === target);
    } else if (userDistrictFilter === 'has_faculty_index') {
      list = list.filter(u => Boolean((u.facultyIndex || '').trim()));
    }

    const q = userSearch.trim().toLowerCase();
    if (q) {
      list = list.filter(u =>
        (u.collegeCode || '').toLowerCase().includes(q) ||
        (u.collegeName || '').toLowerCase().includes(q) ||
        (u.collegeDistrict || '').toLowerCase().includes(q) ||
        (u.name || '').toLowerCase().includes(q) ||
        (u.mobile || '').toLowerCase().includes(q) ||
        (u.email || '').toLowerCase().includes(q) ||
        (u.facultyIndex || '').toLowerCase().includes(q)
      );
    }
    return list;
  }, [userDetails, userDistrictFilter, userSearch]);

  const paginatedUserDetails = useMemo(() => {
    const start = userPage * userPageSize;
    return filteredUserDetails.slice(start, start + userPageSize);
  }, [filteredUserDetails, userPage, userPageSize]);

  const totalUserPages = Math.ceil(filteredUserDetails.length / userPageSize) || 1;

  const handleCopyFilteredUserEmails = () => {
    const valid = Array.from(new Set(
      filteredUserDetails.map(u => (u.email || '').trim()).filter(e => e.includes('@'))
    ));
    if (valid.length === 0) {
      setStatusAlert({ type: 'warning', message: 'No valid email addresses found in current filter.' });
      return;
    }
    navigator.clipboard?.writeText(valid.join('; '));
    setStatusAlert({
      type: 'success',
      message: `Copied ${valid.length} unique email addresses from User Details to clipboard.`
    });
  };

  const handleExportUserDetailsToExcel = () => {
    try {
      const wb = XLSX.utils.book_new();
      const rows = [
        USER_DETAILS_HEADERS,
        ...filteredUserDetails.map(u => [
          u.collegeCode || '',
          u.collegeName || '',
          u.collegeDistrict || '',
          u.name || '',
          u.mobile || '',
          u.email || '',
          u.facultyIndex || ''
        ])
      ];
      const ws = XLSX.utils.aoa_to_sheet(rows);
      ws['!cols'] = [
        { wch: 14 }, { wch: 46 }, { wch: 16 }, { wch: 30 }, { wch: 15 }, { wch: 34 }, { wch: 16 }
      ];
      XLSX.utils.book_append_sheet(wb, ws, 'User_Details');
      XLSX.writeFile(wb, 'Kannur_University_User_Details.xlsx');
      setStatusAlert({
        type: 'success',
        message: `Exported ${filteredUserDetails.length} user records to Kannur_University_User_Details.xlsx.`
      });
    } catch (err) {
      console.error('Export user details error:', err);
      setStatusAlert({ type: 'error', message: `Export failed: ${err.message}` });
    }
  };

  const handleResetUserDetails = async () => {
    setUserDetailsLoading(true);
    const { records, source } = await fetchUserDetailsFromSupabase(supabase, user?.id);
    setUserDetailsLoading(false);
    setUserPage(0);
    if (records.length > 0) {
      setUserDetails(records);
      setStatusAlert({
        type: 'success',
        message: `Loaded ${records.length} user records from authenticated storage (${source}).`
      });
    } else {
      setStatusAlert({
        type: 'info',
        message: 'No User Details found in Supabase yet. Upload CollegeUser_Report Excel via "Import Excel / CSV" above to populate and sync.'
      });
    }
  };

  const handleOpenAddUser = () => {
    setUserForm({
      collegeCode: '',
      collegeName: '',
      collegeDistrict: '',
      name: '',
      mobile: '',
      email: '',
      facultyIndex: ''
    });
    setEditingUserIdx(null);
    setShowUserModal('add');
  };

  const handleOpenEditUser = (item, idx) => {
    setUserForm({
      collegeCode: item.collegeCode || '',
      collegeName: item.collegeName || '',
      collegeDistrict: item.collegeDistrict || '',
      name: item.name || '',
      mobile: item.mobile || '',
      email: item.email || '',
      facultyIndex: item.facultyIndex || ''
    });
    setEditingUserIdx(idx);
    setShowUserModal('edit');
  };

  const handleSaveUserForm = (e) => {
    e?.preventDefault();
    const record = {
      collegeCode: userForm.collegeCode.trim().toUpperCase(),
      collegeName: userForm.collegeName.trim(),
      collegeDistrict: userForm.collegeDistrict.trim(),
      name: userForm.name.trim(),
      mobile: userForm.mobile.trim(),
      email: userForm.email.trim(),
      facultyIndex: userForm.facultyIndex.trim()
    };

    if (!record.name && !record.collegeName) {
      setStatusAlert({ type: 'warning', message: 'Please provide at least Name and College Name.' });
      return;
    }

    const dup = findDuplicateUserDetail(
      record,
      userDetails,
      showUserModal === 'edit' && editingUserIdx !== null ? editingUserIdx : -1
    );
    if (dup) {
      setStatusAlert({
        type: 'warning',
        message: `Duplicate blocked: a record for ${dup.reason} already exists in User Details.`
      });
      return;
    }

    if (showUserModal === 'add') {
      saveUserDetailsDirectory([record, ...userDetails]);
      setStatusAlert({ type: 'success', message: `Added user "${record.name || record.email}" to User Details.` });
    } else if (showUserModal === 'edit' && editingUserIdx !== null) {
      const updated = [...userDetails];
      updated[editingUserIdx] = record;
      saveUserDetailsDirectory(updated);
      setStatusAlert({ type: 'success', message: `Updated user record for "${record.name || record.email}".` });
    }
    setShowUserModal(false);
  };

  const handleDeduplicateUserDetails = () => {
    const { records: unique, removedCount } = dedupeUserDetails(userDetails);
    if (removedCount === 0) {
      setStatusAlert({
        type: 'info',
        message: `Checked ${userDetails.length} records: zero duplicates found (all unique).`
      });
      return;
    }
    saveUserDetailsDirectory(unique);
    setUserPage(0);
    setStatusAlert({
      type: 'success',
      message: `Removed ${removedCount} duplicate entries. ${unique.length} unique User Details records saved & synced.`
    });
  };

  const handleDeleteUser = async (idx) => {
    const item = userDetails[idx];
    if (!item) return;
    if ((await confirmDialog({ title: 'Delete user details?', message: `Delete "${item.name || item.email}" from User Details?`, confirmLabel: 'Delete' }))) {
      saveUserDetailsDirectory(userDetails.filter((_, i) => i !== idx));
      setStatusAlert({ type: 'success', message: `Deleted "${item.name || item.email}" from User Details.` });
    }
  };

  // Column Sort Handler
  const handleSort = (column) => {
    setSortConfig(prev => {
      if (prev.column === column) {
        if (prev.direction === 'asc') return { column, direction: 'desc' };
        return { column: null, direction: 'asc' };
      }
      return { column, direction: 'asc' };
    });
  };

  // Programme Modal Handlers (Admission Year + 1 to 10 Terms with Year, Term & Term Name)
  const handleOpenAddProgram = () => {
    setProgForm({
      pgmName: '',
      admissionYear: progYearFilter !== 'all' ? progYearFilter : '2025',
      code: '',
      workflowId: '',
      portalProgramName: '',
      termDetails: [{ year: 'Year I', term: 'SEMESTER I', name: '' }]
    });
    setProgModalState({ mode: 'add', editIndex: null });
  };

  const handleOpenEditProgram = (item) => {
    const norm = normalizeProgramEntry(item);
    const list = lookups.program || [];
    const realIdx = list.indexOf(item);
    setProgForm({
      pgmName: norm.pgmName,
      admissionYear: norm.admissionYear || '2025',
      code: norm.code,
      workflowId: norm.workflowId,
      portalProgramName: norm.portalProgramName,
      termDetails: norm.termDetails.length > 0 ? norm.termDetails.map(d => ({ ...d })) : [{ year: 'Year I', term: 'SEMESTER I', name: '' }]
    });
    setProgModalState({ mode: 'edit', editIndex: realIdx >= 0 ? realIdx : null });
  };

  const handleOpenCloneYearProgram = (item) => {
    const norm = normalizeProgramEntry(item);
    const baseYearNum = Number(norm.admissionYear);
    const existingYearsForProg = new Set(
      (lookups.program || [])
        .map(normalizeProgramEntry)
        .filter(p => normalizeLookupKey(p.pgmName) === normalizeLookupKey(norm.pgmName))
        .map(p => p.admissionYear)
    );
    let suggestedYear = '2024';
    if (!Number.isNaN(baseYearNum) && baseYearNum > 2000) {
      if (!existingYearsForProg.has(String(baseYearNum - 1))) {
        suggestedYear = String(baseYearNum - 1);
      } else if (!existingYearsForProg.has(String(baseYearNum + 1))) {
        suggestedYear = String(baseYearNum + 1);
      } else {
        suggestedYear = '';
      }
    }
    const replaceYearText = (str) => {
      if (!str || !norm.admissionYear || !suggestedYear) return str;
      return str.replace(new RegExp(norm.admissionYear, 'g'), suggestedYear);
    };
    setProgForm({
      pgmName: norm.pgmName,
      admissionYear: suggestedYear,
      code: norm.code,
      workflowId: norm.workflowId,
      portalProgramName: replaceYearText(norm.portalProgramName),
      termDetails: norm.termDetails.length > 0
        ? norm.termDetails.map(d => ({ ...d, name: replaceYearText(d.name) }))
        : [{ year: 'Year I', term: 'SEMESTER I', name: '' }]
    });
    setProgModalState({ mode: 'add', editIndex: null });
  };

  const handleSaveProgramModal = (e) => {
    e?.preventDefault();
    const pgmName = progForm.pgmName.trim();
    const admissionYear = progForm.admissionYear.trim() || extractAdmissionYear(progForm.portalProgramName);
    const code = progForm.code.trim();
    const workflowId = progForm.workflowId.trim();
    const portalProgramName = progForm.portalProgramName.trim();
    const cleanedTermDetails = [];
    const seenTerms = new Set();

    for (const rawRow of (progForm.termDetails || [])) {
      const name = String(rawRow?.name || '').trim();
      if (!name) continue;
      const key = name.toLowerCase();
      if (seenTerms.has(key)) {
        setStatusAlert({ type: 'warning', message: `Duplicate blocked: Programme Term Name "${name}" is listed more than once.` });
        return;
      }
      seenTerms.add(key);
      const parsedMeta = parseProgramTermMetadata({
        year: String(rawRow?.year || '').trim(),
        term: String(rawRow?.term || '').trim(),
        name
      });
      cleanedTermDetails.push(parsedMeta);
    }

    if (!pgmName || !admissionYear || !code || !workflowId || !portalProgramName || cleanedTermDetails.length === 0) {
      setStatusAlert({
        type: 'warning',
        message: 'Please fill Admission Portal Programme Name, Admission Year, ProgramCode, workFlowId, Our Portal Programme Name, and at least 1 Programme Term Name.'
      });
      return;
    }

    if (cleanedTermDetails.length > MAX_PROGRAM_TERMS) {
      setStatusAlert({ type: 'warning', message: `A programme can have at most ${MAX_PROGRAM_TERMS} programme terms.` });
      return;
    }

    const list = lookups.program || [];
    const editIdx = progModalState?.mode === 'edit' ? progModalState.editIndex : null;
    const candidateKey = getProgramIdentityKey({ pgmName, admissionYear, portalProgramName });
    const dupProg = list.some((item, i) => i !== editIdx && getProgramIdentityKey(item) === candidateKey);
    if (dupProg) {
      setStatusAlert({
        type: 'warning',
        message: `Duplicate blocked: Programme "${pgmName}" for Admission Year "${admissionYear}" already exists. Choose a different Admission Year or edit the existing entry.`
      });
      return;
    }

    const savedEntry = {
      ...normalizeProgramEntry({
        pgmName,
        admissionYear,
        code,
        workflowId,
        portalProgramName,
        termDetails: cleanedTermDetails,
        name: cleanedTermDetails[0].name
      }),
      _edited: true
    };

    let updatedList;
    if (progModalState?.mode === 'edit' && editIdx !== null && editIdx >= 0 && editIdx < list.length) {
      updatedList = [...list];
      updatedList[editIdx] = savedEntry;
    } else {
      updatedList = [savedEntry, ...list];
    }

    updateLookups({ ...lookups, program: updatedList });
    setProgModalState(null);
    setStatusAlert({
      type: 'success',
      message: `${progModalState?.mode === 'edit' ? 'Updated' : 'Added'} Programme "${pgmName}" (Admission ${admissionYear}) with ${savedEntry.termDetails.length} term(s).`
    });
  };

  // Add Entry Handler
  const handleAdd = (e) => {
    e?.preventDefault();

    if (activeTab === 'program') {
      handleOpenAddProgram();
      return;
    }

    if (activeTab === 'college') {
      const id = newClgId.trim();
      const code = newClgCode.trim() || id;
      const name = newClgName.trim();
      const clgRef = newClgRef.trim() || name;

      if (!id || !name) {
        setStatusAlert({
          type: 'warning',
          message: 'Please fill at least CollegeId and College Name.'
        });
        return;
      }

      const exists = (lookups.college || []).some(item => (item.id || '') === id || (item.name || '').toLowerCase() === name.toLowerCase());
      if (exists) {
        setStatusAlert({
          type: 'warning',
          message: `College with ID ${id} or Name "${name}" already exists.`
        });
        return;
      }

      const updatedTabList = [{ id, code, name, clgRef }, ...(lookups.college || [])];
      updateLookups({ ...lookups, college: updatedTabList });
      setNewClgId('');
      setNewClgCode('');
      setNewClgName('');
      setNewClgRef('');
      setIsAddFormOpen(false);
      setStatusAlert({
        type: 'success',
        message: `Successfully added College "${name}" (ID: ${id}).`
      });
      return;
    }

    // Simple lookup add
    const trimmedName = newName.trim();
    const trimmedId = newId.trim();

    if (!trimmedName || !trimmedId) {
      setStatusAlert({
        type: 'warning',
        message: 'Both Name and ID are required to add an entry.'
      });
      return;
    }

    const exists = currentList.some(item => (item.name || '').toLowerCase() === trimmedName.toLowerCase());
    if (exists) {
      setStatusAlert({
        type: 'warning',
        message: `Entry "${trimmedName}" already exists in ${currentTabConfig.label}.`
      });
      return;
    }

    const updatedTabList = [{ name: trimmedName, id: trimmedId }, ...currentList];
    updateLookups({ ...lookups, [activeTab]: updatedTabList });
    setNewName('');
    setNewId('');
    setIsAddFormOpen(false);
    setStatusAlert({
      type: 'success',
      message: `Added "${trimmedName}" -> "${trimmedId}" to ${currentTabConfig.label}.`
    });
  };

  // Inline Edit Handlers
  const handleStartEdit = (item, targetTab = activeTab) => {
    if (targetTab === 'program') {
      handleOpenEditProgram(item);
      return;
    }

    setEditingTargetTab(targetTab);
    const list = lookups[targetTab] || [];
    const realIdx = list.indexOf(item);
    setEditingIdx(realIdx);

    if (targetTab === 'college') {
      setEditClgId(item.id || '');
      setEditClgCode(item.code || '');
      setEditClgName(item.name || '');
      setEditClgRef(item.clgRef || '');
    } else {
      setEditName(item.name || '');
      setEditId(item.id || '');
    }
  };

  const handleSaveEdit = (targetTab = activeTab) => {
    const list = lookups[targetTab] || [];
    if (editingIdx === null || editingIdx < 0 || editingIdx >= list.length) return;

    const updatedTabList = [...list];

    if (targetTab === 'college') {
      const id = editClgId.trim();
      const code = editClgCode.trim() || id;
      const name = editClgName.trim();
      const clgRef = editClgRef.trim() || name;
      if (!id || !name) {
        setStatusAlert({ type: 'warning', message: 'CollegeId and College Name are required.' });
        return;
      }
      const dupClg = list.some(
        (item, i) => i !== editingIdx && ((item.id || '').trim() === id || (item.name || '').trim().toLowerCase() === name.toLowerCase())
      );
      if (dupClg) {
        setStatusAlert({ type: 'warning', message: `Duplicate blocked: College ID ${id} or Name "${name}" already exists.` });
        return;
      }
      updatedTabList[editingIdx] = { id, code, name, clgRef, _edited: true };
    } else {
      const name = editName.trim();
      const id = editId.trim();
      if (!name || !id) {
        setStatusAlert({ type: 'warning', message: 'Name and ID are required.' });
        return;
      }
      const dupItem = list.some((item, i) => i !== editingIdx && (item.name || '').trim().toLowerCase() === name.toLowerCase());
      if (dupItem) {
        setStatusAlert({ type: 'warning', message: `Duplicate blocked: "${name}" already exists in ${targetTab.toUpperCase()}.` });
        return;
      }
      updatedTabList[editingIdx] = { name, id };
    }

    updateLookups({ ...lookups, [targetTab]: updatedTabList });
    setEditingIdx(null);
    setEditingTargetTab(null);
    setStatusAlert({
      type: 'success',
      message: `Updated entry in ${targetTab.toUpperCase()}.`
    });
  };

  const handleDelete = async (item, targetTab = activeTab) => {
    const list = lookups[targetTab] || [];
    const realIdx = list.indexOf(item);
    if (realIdx === -1) return;

    const label = targetTab === 'program' ? item.pgmName : (targetTab === 'college' ? item.name : item.name);
    if (!(await confirmDialog({ title: 'Delete definition?', message: `Delete "${label}" from master definitions?`, confirmLabel: 'Delete' }))) return;

    const updatedTabList = list.filter((_, i) => i !== realIdx);
    updateLookups({ ...lookups, [targetTab]: updatedTabList });
    setEditingIdx(null);
    setStatusAlert({
      type: 'success',
      message: `Deleted "${label}" from ${targetTab}.`
    });
  };

  // Bulk Delete
  const handleBulkDelete = async () => {
    if (selectedRowKeys.size === 0) return;
    if (!(await confirmDialog({ title: 'Delete selected entries?', message: `Delete ${selectedRowKeys.size} selected entries from ${currentTabConfig.label}?`, confirmLabel: 'Delete all selected' }))) return;

    const updatedTabList = currentList.filter((item, idx) => {
      const key = `${activeTab}_${idx}_${item.id || item.code || item.name}`;
      return !selectedRowKeys.has(key);
    });

    updateLookups({ ...lookups, [activeTab]: updatedTabList });
    setSelectedRowKeys(new Set());
    setStatusAlert({
      type: 'success',
      message: `Removed ${selectedRowKeys.size} entries from ${currentTabConfig.label}.`
    });
  };

  // Reset to Defaults
  const handleConfirmReset = () => {
    updateLookups(DEFAULT_LOOKUP_DATA);
    setEditingIdx(null);
    setPage(0);
    setShowResetConfirmModal(false);
    setStatusAlert({
      type: 'success',
      message: 'Reset all 9 master ID definitions to official Kannur University defaults.'
    });
  };

  // File Upload Ingestion
  const handleFileUpload = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsProcessing(true);
    setStatusAlert({
      type: 'info',
      message: `Analyzing spreadsheet "${file.name}"...`
    });

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const { imported, summary, total } = parseUploadedLookupSpreadsheet(workbook, activeTab);

        // Check for User Details sheet or columns (College Code, College Name, College District, Name, Mobile, Email, Faculty Index)
        let userImportCount = 0;
        const importedUserRows = [];
        for (const sheetName of workbook.SheetNames) {
          const sheet = workbook.Sheets[sheetName];
          if (!sheet) continue;
          const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
          const parsedUsers = parseUserDetailsFromAoA(aoa);
          if (parsedUsers.length > 0) {
            for (let i = 0; i < parsedUsers.length; i++) importedUserRows.push(parsedUsers[i]);
          }
        }
        let userSkippedCount = 0;
        if (importedUserRows.length > 0) {
          const prevUnique = dedupeUserDetails(userDetails).records;
          const combined = dedupeUserDetails([...prevUnique, ...importedUserRows]);
          userImportCount = Math.max(0, combined.records.length - prevUnique.length);
          userSkippedCount = Math.max(0, importedUserRows.length - userImportCount);
          if (combined.records.length !== userDetails.length || userImportCount > 0) {
            saveUserDetailsDirectory(combined.records);
          }
        }

        // Check for College Email Directory sheet or columns (skip sheets that are pure User Details faculty rosters)
        let emailImportCount = 0;
        const newEmails = [...emailDirectory];
        if (importedUserRows.length === 0) {
          for (const sheetName of workbook.SheetNames) {
            const sheet = workbook.Sheets[sheetName];
            if (!sheet) continue;
            const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
            if (!aoa || aoa.length < 2) continue;

            for (let rIdx = 0; rIdx < Math.min(5, aoa.length); rIdx++) {
              const row = aoa[rIdx];
              if (!Array.isArray(row)) continue;
              let codeCol = -1, nameCol = -1, emailCol = -1;
              row.forEach((cell, idx) => {
                const val = String(cell || '').toLowerCase().replace(/[^a-z0-9]/g, '');
                if (['email', 'collegeemail', 'mail', 'principalemail', 'officialemail', 'emailid'].includes(val)) emailCol = idx;
                if (['collegecode', 'code', 'venuecode', 'colcode'].includes(val)) codeCol = idx;
                if (['collegename', 'name', 'venuename', 'college', 'centername'].includes(val)) nameCol = idx;
              });

              if (emailCol !== -1 && (codeCol !== -1 || nameCol !== -1)) {
                for (let r = rIdx + 1; r < aoa.length; r++) {
                  const dataRow = aoa[r];
                  if (!Array.isArray(dataRow)) continue;
                  const email = String(dataRow[emailCol] || '').trim().toLowerCase();
                  const code = String(codeCol !== -1 ? dataRow[codeCol] : '').trim().toUpperCase();
                  const name = String(nameCol !== -1 ? dataRow[nameCol] : code).trim();
                  if (email && email.includes('@')) {
                    const existingIdx = newEmails.findIndex(e => (e.code && e.code === code) || (e.name && e.name.toLowerCase() === name.toLowerCase()));
                    if (existingIdx !== -1) {
                      newEmails[existingIdx] = { ...newEmails[existingIdx], email, name: name || newEmails[existingIdx].name, code: code || newEmails[existingIdx].code };
                      emailImportCount++;
                    } else if (code || name) {
                      newEmails.push({ code: code || name.slice(0, 3).toUpperCase(), name, email });
                      emailImportCount++;
                    }
                  }
                }
                break;
              }
            }
          }
        }

        if (emailImportCount > 0) {
          saveCollegeEmailDirectory(dedupeCollegeEmails(newEmails).records);
        }

        if (total === 0 && emailImportCount === 0 && importedUserRows.length === 0) {
          setStatusAlert({
            type: 'warning',
            message: `No matching master columns found in "${file.name}". Expected headers like "Programme Name (Reference)", "ProgramCode", "CollegeId", "College Name", "Official Email ID", or User Details ("College Code", "Name", "Mobile", "Email", "Faculty Index").`
          });
          setIsProcessing(false);
          return;
        }

        const merged = { ...lookups };

        // Merge Programmes (keyed by pgmName + admissionYear, supporting multi-year variants & 1..10 terms)
        if (imported.program && imported.program.length > 0) {
          const nextPrograms = [...(merged.program || [])];
          const indexByIdentity = new Map(nextPrograms.map((x, idx) => [getProgramIdentityKey(x), idx]));
          for (const rawImp of imported.program) {
            const imp = normalizeProgramEntry(rawImp);
            const idKey = getProgramIdentityKey(imp);
            if (!idKey) continue;
            if (!indexByIdentity.has(idKey)) {
              indexByIdentity.set(idKey, nextPrograms.length);
              nextPrograms.unshift(imp);
            } else {
              const existingIdx = indexByIdentity.get(idKey);
              const existing = normalizeProgramEntry(nextPrograms[existingIdx]);
              const combinedTermDetails = [...existing.termDetails, ...imp.termDetails];
              const updated = {
                ...normalizeProgramEntry({
                  ...existing,
                  admissionYear: imp.admissionYear || existing.admissionYear,
                  portalProgramName: imp.portalProgramName || existing.portalProgramName,
                  termDetails: combinedTermDetails
                }),
                _edited: true
              };
              nextPrograms[existingIdx] = updated;
            }
          }
          merged.program = nextPrograms;
        }

        // Merge Colleges (check both ID and Name to prevent duplicate colleges)
        if (imported.college && imported.college.length > 0) {
          const existingIds = new Set((merged.college || []).map(x => String(x.id || '').trim()));
          const existingNames = new Set((merged.college || []).map(x => String(x.name || '').trim().toLowerCase()));
          const toAdd = imported.college.filter((x) => {
            const cid = String(x.id || '').trim();
            const cname = String(x.name || '').trim().toLowerCase();
            if ((cid && existingIds.has(cid)) || (cname && existingNames.has(cname))) return false;
            if (cid) existingIds.add(cid);
            if (cname) existingNames.add(cname);
            return true;
          });
          merged.college = [...toAdd, ...(merged.college || [])];
        }

        // Merge standard 2-column lists
        for (const key of Object.keys(imported)) {
          if (key === 'program' || key === 'college') continue;
          if (Array.isArray(imported[key]) && imported[key].length > 0) {
            const existingNames = new Set((merged[key] || []).map(x => (x.name || '').toLowerCase()));
            const toAdd = imported[key].filter(x => !existingNames.has(x.name.toLowerCase()));
            merged[key] = [...toAdd, ...(merged[key] || [])];
          }
        }

        if (total > 0) {
          updateLookups(merged);
        }

        const summaryText = Object.entries(summary)
          .filter(([_, count]) => count > 0)
          .map(([k, count]) => `${count} ${k}`)
          .join(', ');

        const emailText = emailImportCount > 0 ? ` + ${emailImportCount} College Emails` : '';
        const userText = importedUserRows.length > 0
          ? ` + ${userImportCount} new unique User Details (${userSkippedCount} duplicate rows skipped)`
          : '';

        setStatusAlert({
          type: 'success',
          message: `Successfully ingested spreadsheet "${file.name}": ${summaryText ? summaryText : ''}${emailText}${userText}. Saved to active definitions.`
        });
      } catch (err) {
        console.error('Lookup upload error:', err);
        setStatusAlert({
          type: 'error',
          message: `Failed to parse file: ${err.message}`
        });
      } finally {
        setIsProcessing(false);
        if (fileInputRef.current) fileInputRef.current.value = '';
      }
    };

    reader.onerror = () => {
      setStatusAlert({
        type: 'error',
        message: 'Failed to read file from disk.'
      });
      setIsProcessing(false);
    };

    reader.readAsArrayBuffer(file);
  };

  const extraTermHeaders = Array.from({ length: MAX_PROGRAM_TERMS - 1 }, (_, i) => `Programme Term ${i + 2}`);
  const programExportHeaders = [
    'Programme Name (Reference)',
    'Admission Year',
    'ProgramCode',
    'workFlowId',
    'Portal Program Name',
    'Program Name',
    ...extraTermHeaders
  ];

  const serializeProgramExportCells = (rawProg) => {
    if (!rawProg || (!rawProg.pgmName && !rawProg.name)) {
      return new Array(6 + extraTermHeaders.length).fill('');
    }
    const p = normalizeProgramEntry(rawProg);
    const termCells = Array.from({ length: MAX_PROGRAM_TERMS }, (_, i) => p.terms[i] || '');
    return [p.pgmName, p.admissionYear, p.code, p.workflowId, p.portalProgramName, ...termCells];
  };

  // Download Guided Master Template (3 sample rows per directory + Instructions_Guide)
  const handleDownloadSideBySideTemplate = () => {
    downloadGuidedExcelTemplate(buildMasterLookupTemplateSpec(MAX_PROGRAM_TERMS));
    setStatusAlert({
      type: 'success',
      message: 'Downloaded Programme_and_College_Master_Template.xlsx with 3 sample rows per sheet and Instructions_Guide.'
    });
  };

  const handleDownloadTabTemplate = (tabKey) => {
    const spec = buildLookupTabTemplateSpec(tabKey, MAX_PROGRAM_TERMS);
    downloadGuidedExcelTemplate(spec);
    setStatusAlert({
      type: 'success',
      message: `Downloaded ${spec.filename} with 3 sample rows and column Instructions_Guide.`
    });
  };

  // Export full defined workbook
  const handleExportAllToExcel = () => {
    try {
      const wb = XLSX.utils.book_new();

      // Sheet 1: Side-by-side Programme & College
      const maxRows = Math.max((lookups.program || []).length, (lookups.college || []).length);
      const combinedRows = [
        [
          ...programExportHeaders,
          '',
          'CollegeId',
          'CollegeCode',
          'College Name',
          'CLG Name'
        ]
      ];

      for (let i = 0; i < maxRows; i++) {
        const p = (lookups.program || [])[i] || {};
        const c = (lookups.college || [])[i] || {};
        combinedRows.push([
          ...serializeProgramExportCells(p),
          '',
          c.id || '',
          c.code || '',
          c.name || '',
          c.clgRef || ''
        ]);
      }

      const wsCombined = XLSX.utils.aoa_to_sheet(combinedRows);
      wsCombined['!cols'] = [
        { wch: 45 }, { wch: 14 }, { wch: 15 }, { wch: 12 }, { wch: 62 }, ...Array.from({ length: MAX_PROGRAM_TERMS }, () => ({ wch: 68 })), { wch: 4 },
        { wch: 12 }, { wch: 14 }, { wch: 38 }, { wch: 65 }
      ];
      XLSX.utils.book_append_sheet(wb, wsCombined, 'Master_Programme_College');

      // Sheet 2: Kannur University College Email Directory
      const emailRows = [
        ['Sl No', 'College Code', 'College / Examination Venue Name', 'Official Email ID', 'Domain', 'Status'],
        ...emailDirectory.map((e, idx) => [
          idx + 1,
          e.code || '',
          e.name || '',
          e.email || '',
          (e.email || '').split('@')[1] || '',
          'Official Kannur University Verified Center'
        ])
      ];
      const wsEmail = XLSX.utils.aoa_to_sheet(emailRows);
      wsEmail['!cols'] = [
        { wch: 8 }, { wch: 15 }, { wch: 60 }, { wch: 42 }, { wch: 22 }, { wch: 38 }
      ];
      XLSX.utils.book_append_sheet(wb, wsEmail, 'College_Email_Directory');

      // Sheet 3: Kannur University User Details
      const userExportRows = [
        USER_DETAILS_HEADERS,
        ...userDetails.map(u => [
          u.collegeCode || '',
          u.collegeName || '',
          u.collegeDistrict || '',
          u.name || '',
          u.mobile || '',
          u.email || '',
          u.facultyIndex || ''
        ])
      ];
      const wsUsers = XLSX.utils.aoa_to_sheet(userExportRows);
      wsUsers['!cols'] = [
        { wch: 14 }, { wch: 46 }, { wch: 16 }, { wch: 30 }, { wch: 15 }, { wch: 34 }, { wch: 16 }
      ];
      XLSX.utils.book_append_sheet(wb, wsUsers, 'User_Details');

      // Individual sheets for each lookup type
      for (const config of LOOKUP_TAB_CONFIG) {
        const list = lookups[config.key] || [];
        let rows = [];

        if (config.key === 'program') {
          rows = [
            programExportHeaders,
            ...list.map(x => serializeProgramExportCells(x))
          ];
        } else if (config.key === 'college') {
          rows = [
            ['CollegeId', 'CollegeCode', 'College Name', 'CLG Name'],
            ...list.map(x => [x.id, x.code, x.name, x.clgRef])
          ];
        } else {
          rows = [
            [config.nameHeader, config.idHeader],
            ...list.map(x => [x.name, x.id])
          ];
        }

        const ws = XLSX.utils.aoa_to_sheet(rows);
        XLSX.utils.book_append_sheet(wb, ws, config.label.slice(0, 31));
      }

      // Dedicated Structured Programme Terms Sheet (Admission Year + Year + Term + Term Name, 1 to 10 terms per programme)
      const termDetailRows = [
        ['Programme Name (Reference)', 'Admission Year', 'ProgramCode', 'workFlowId', 'Portal Program Name', 'Term #', 'Programme Year', 'Programme Term', 'Programme Term Name']
      ];
      for (const rawP of (lookups.program || [])) {
        const p = normalizeProgramEntry(rawP);
        p.termDetails.forEach((td, tIdx) => {
          termDetailRows.push([
            p.pgmName,
            p.admissionYear,
            p.code,
            p.workflowId,
            p.portalProgramName,
            tIdx + 1,
            td.year,
            td.term,
            td.name
          ]);
        });
      }
      const wsTerms = XLSX.utils.aoa_to_sheet(termDetailRows);
      wsTerms['!cols'] = [
        { wch: 42 }, { wch: 14 }, { wch: 14 }, { wch: 10 }, { wch: 58 }, { wch: 8 }, { wch: 12 }, { wch: 14 }, { wch: 74 }
      ];
      XLSX.utils.book_append_sheet(wb, wsTerms, 'Programme_Terms');

      XLSX.writeFile(wb, 'Defined_Admission_Master_Lookups.xlsx');
      setStatusAlert({
        type: 'success',
        message: 'Downloaded Defined_Admission_Master_Lookups.xlsx containing all 9 master tables, College Email Directory & User Details.'
      });
    } catch (err) {
      console.error('Export error:', err);
      setStatusAlert({
        type: 'error',
        message: `Export failed: ${err.message}`
      });
    }
  };

  const renderProgramDetailsCell = (rawItem, expandKey, showAdmissionName = true) => {
    const norm = normalizeProgramEntry(rawItem);
    const termDetails = norm.termDetails.length > 0
      ? norm.termDetails
      : (norm.name ? [parseProgramTermMetadata(norm.name)] : []);
    const isExpanded = expandedProgKey === expandKey;

    const renderTermBadges = (td) => (
      <span style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', marginRight: '6px' }}>
        {td.year && (
          <span style={{
            padding: '1px 6px',
            borderRadius: '4px',
            background: 'rgba(79, 70, 229, 0.1)',
            color: '#4f46e5',
            fontWeight: 700,
            fontSize: '10px'
          }}>
            {td.year}
          </span>
        )}
        {td.year && td.term && <span style={{ color: 'var(--muted)' }}> · </span>}
        {td.term && (
          <span style={{
            padding: '1px 6px',
            borderRadius: '4px',
            background: 'rgba(5, 150, 105, 0.12)',
            color: 'var(--success-ink)',
            fontWeight: 700,
            fontSize: '10px'
          }}>
            {td.term}
          </span>
        )}
        {(td.year || td.term) && <span style={{ color: 'var(--muted)' }}> · </span>}
      </span>
    );

    return (
      <div>
        {showAdmissionName && (
          <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
            {norm.admissionYear && (
              <span style={{
                padding: '1px 6px',
                borderRadius: '4px',
                background: 'rgba(217, 119, 6, 0.12)',
                color: 'var(--warning-ink)',
                border: '1px solid rgba(217, 119, 6, 0.3)',
                fontWeight: 700,
                fontSize: '10px',
                fontFamily: 'monospace'
              }}>
                Adm {norm.admissionYear}
              </span>
            )}
            <span style={{ fontWeight: 700, color: 'var(--ink)' }}>{norm.pgmName}</span>
          </div>
        )}
        {norm.portalProgramName && (
          <div style={{ fontSize: '10.5px', color: 'var(--success-ink)', fontWeight: 600, marginTop: showAdmissionName ? '4px' : 0 }}>
            Our Portal: <span style={{ fontWeight: 500 }}>{norm.portalProgramName}</span>
          </div>
        )}
        {termDetails.length > 0 && (
          <div style={{ fontSize: '10.5px', color: 'var(--muted)', fontWeight: 400, marginTop: '4px', lineHeight: 1.55 }}>
            <div>
              {renderTermBadges(termDetails[0])}
              <span style={{ fontWeight: 600, color: 'var(--ink)' }}>Term Name: </span>
              <span>{termDetails[0].name}</span>
              {termDetails.length > 1 && (
                <button
                  type="button"
                  onClick={() => setExpandedProgKey(isExpanded ? null : expandKey)}
                  style={{
                    marginLeft: '6px',
                    padding: '1px 6px',
                    fontSize: '10px',
                    fontWeight: 700,
                    borderRadius: '10px',
                    border: '1px solid rgba(5, 150, 105, 0.3)',
                    background: 'rgba(5, 150, 105, 0.1)',
                    color: '#059669',
                    cursor: 'pointer'
                  }}
                >
                  {isExpanded ? `Hide Terms (${termDetails.length}/${MAX_PROGRAM_TERMS})` : `+${termDetails.length - 1} More (${termDetails.length}/${MAX_PROGRAM_TERMS} Terms)`}
                </button>
              )}
            </div>
            {isExpanded && termDetails.length > 1 && (
              <div style={{ marginTop: '5px', paddingLeft: '8px', borderLeft: '2px solid rgba(5, 150, 105, 0.3)', display: 'flex', flexDirection: 'column', gap: '4px' }}>
                {termDetails.slice(1).map((td, tIdx) => (
                  <div key={tIdx} style={{ fontSize: '10.5px', color: 'var(--muted)' }}>
                    <span style={{ fontWeight: 600, color: 'var(--ink)', marginRight: '5px' }}>#{tIdx + 2} </span>
                    {renderTermBadges(td)}
                    <span>{td.name}</span>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}
      </div>
    );
  };

  return (
    <div style={{ minHeight: '100vh', width: '100%', background: 'var(--bg)', color: 'var(--ink)', display: 'flex', flexDirection: 'column', boxSizing: 'border-box' }}>
      {/* Hidden File Input */}
      <input
        type="file"
        ref={fileInputRef}
        onChange={handleFileUpload}
        accept=".xlsx,.xls,.csv"
        style={{ display: 'none' }}
      />

      {/* Top Header Command Bar */}
      <header className="og-glass-nav" style={{
        display: 'flex',
        justifyContent: 'space-between',
        alignItems: 'center',
        padding: '12px 24px',
        borderBottom: '1px solid var(--line)',
        position: 'sticky',
        top: 0,
        zIndex: 50,
        flexWrap: 'wrap',
        gap: '12px'
      }}>
        {/* Left: Branding & Breadcrumbs */}
        <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
          <Link to="/" className="og-back-btn">
            <ArrowLeft size={14} /> Portal
          </Link>
          <div style={{ height: '18px', width: '1px', background: 'var(--line)' }} />
          <div>
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
              <span style={{
                padding: '4px',
                borderRadius: '6px',
                background: 'var(--accent-soft)',
                color: 'var(--accent)',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center'
              }}>
                <Database size={16} />
              </span>
              <h1 style={{ fontSize: '17px', fontWeight: 800, margin: 0, letterSpacing: '-0.2px' }}>
                Programme &amp; College Master Definitions
              </h1>
              <span style={{
                fontSize: '11px',
                fontWeight: 700,
                padding: '2px 8px',
                borderRadius: '12px',
                background: 'var(--accent-soft)',
                color: 'var(--accent)',
                border: '1px solid var(--line)'
              }}>
                {totalEntriesCount} Masters Loaded
              </span>
            </div>
            <p style={{ margin: '2px 0 0 0', fontSize: '11.5px', color: 'var(--muted)' }}>
              Canonical master reference directory for Kannur University admission codes, workflow IDs, campuses, and reservation quotas.
            </p>
          </div>
        </div>

        {/* Right: Actions & Tools */}
        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
          {/* View Mode Toggle: Dual Split vs Tabbed */}
          <div style={{
            display: 'inline-flex',
            background: 'var(--bg)',
            border: '1px solid var(--line)',
            borderRadius: '6px',
            padding: '2px',
            gap: '2px'
          }}>
            <button
              onClick={() => setViewMode('split')}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '5px',
                padding: '5px 10px',
                fontSize: '11.5px',
                fontWeight: 600,
                borderRadius: '4px',
                background: viewMode === 'split' ? 'var(--accent)' : 'transparent',
                color: viewMode === 'split' ? '#fff' : 'var(--muted)',
                border: 'none',
                cursor: 'pointer'
              }}
            >
              <Columns2 size={13} /> Side-by-Side View
            </button>
            <button
              onClick={() => setViewMode('email_directory')}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '5px',
                padding: '5px 10px',
                fontSize: '11.5px',
                fontWeight: 600,
                borderRadius: '4px',
                background: viewMode === 'email_directory' ? '#0284c7' : 'transparent',
                color: viewMode === 'email_directory' ? '#fff' : 'var(--muted)',
                border: 'none',
                cursor: 'pointer'
              }}
            >
              <Mail size={13} /> College Email Directory ({emailDirectory.length})
            </button>
            <button
              onClick={() => setViewMode('user_details')}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '5px',
                padding: '5px 10px',
                fontSize: '11.5px',
                fontWeight: 600,
                borderRadius: '4px',
                background: viewMode === 'user_details' ? '#7c3aed' : 'transparent',
                color: viewMode === 'user_details' ? '#fff' : 'var(--muted)',
                border: 'none',
                cursor: 'pointer'
              }}
            >
              <UserCheck size={13} /> User Details ({userDetails.length})
            </button>
            <button
              onClick={() => setViewMode('subject_codes')}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '5px',
                padding: '5px 10px',
                fontSize: '11.5px',
                fontWeight: 600,
                borderRadius: '4px',
                background: viewMode === 'subject_codes' ? '#0d9488' : 'transparent',
                color: viewMode === 'subject_codes' ? '#fff' : 'var(--muted)',
                border: 'none',
                cursor: 'pointer'
              }}
            >
              <Tag size={13} /> Subject Identification ({subjectList.length})
            </button>
            <button
              onClick={() => setViewMode('fyugp_rules')}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '5px',
                padding: '5px 10px',
                fontSize: '11.5px',
                fontWeight: 600,
                borderRadius: '4px',
                background: viewMode === 'fyugp_rules' ? '#4f46e5' : 'transparent',
                color: viewMode === 'fyugp_rules' ? '#fff' : 'var(--muted)',
                border: 'none',
                cursor: 'pointer'
              }}
            >
              <SlidersHorizontal size={13} /> FYUGP / FYIMP / SLL Rules
            </button>
            <button
              onClick={() => setViewMode('tabbed')}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '5px',
                padding: '5px 10px',
                fontSize: '11.5px',
                fontWeight: 600,
                borderRadius: '4px',
                background: viewMode === 'tabbed' ? 'var(--accent)' : 'transparent',
                color: viewMode === 'tabbed' ? '#fff' : 'var(--muted)',
                border: 'none',
                cursor: 'pointer'
              }}
            >
              <Table size={13} /> All 9 Masters
            </button>
          </div>

          <button
            onClick={() => fileInputRef.current?.click()}
            disabled={isProcessing}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: '6px',
              padding: '6px 12px',
              borderRadius: '6px',
              background: 'var(--accent)',
              color: '#fff',
              fontSize: '12px',
              fontWeight: 600,
              border: 'none',
              cursor: 'pointer'
            }}
          >
            <Upload size={14} /> Upload Spreadsheet
          </button>

          <button
            onClick={handleDownloadSideBySideTemplate}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: '6px',
              padding: '6px 12px',
              borderRadius: '6px',
              background: 'var(--panel)',
              color: 'var(--ink)',
              fontSize: '12px',
              fontWeight: 600,
              border: '1px solid var(--line)',
              cursor: 'pointer'
            }}
          >
            <FileSpreadsheet size={14} color="var(--accent)" /> Side-by-Side Template
          </button>

          <button
            onClick={handleExportAllToExcel}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: '6px',
              padding: '6px 12px',
              borderRadius: '6px',
              background: 'var(--panel)',
              color: 'var(--ink)',
              fontSize: '12px',
              fontWeight: 600,
              border: '1px solid var(--line)',
              cursor: 'pointer'
            }}
          >
            <Download size={14} color="var(--accent)" /> Export All (.xlsx)
          </button>

          <button
            onClick={() => setShowResetConfirmModal(true)}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: '6px',
              padding: '6px 10px',
              borderRadius: '6px',
              background: 'var(--panel)',
              color: 'var(--ink)',
              fontSize: '12px',
              fontWeight: 600,
              border: '1px solid var(--line)',
              cursor: 'pointer'
            }}
          >
            <RotateCcw size={13} color="#d97706" /> Reset Defaults
          </button>

          <button
            onClick={() => setShowGuideModal(true)}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: '6px',
              padding: '6px 10px',
              borderRadius: '6px',
              background: 'var(--panel)',
              color: 'var(--ink)',
              fontSize: '12px',
              fontWeight: 600,
              border: '1px solid var(--line)',
              cursor: 'pointer'
            }}
          >
            <HelpCircle size={14} color="#0284c7" /> Guide
          </button>
          <ThemeToggle compact />
        </div>
      </header>

      {/* Main Content Body */}
      <main style={{ maxWidth: '1440px', width: '100%', margin: '0 auto', padding: '20px 24px', flex: 1, display: 'flex', flexDirection: 'column', gap: '16px', boxSizing: 'border-box' }}>
        {/* Status Alert Banner */}
        {statusAlert && (
          <div style={{
            padding: '10px 16px',
            borderRadius: '8px',
            fontSize: '13px',
            fontWeight: 500,
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            background: statusAlert.type === 'success' ? 'var(--accent-soft)' : statusAlert.type === 'warning' ? 'rgba(217, 119, 6, 0.12)' : 'rgba(220, 38, 38, 0.12)',
            color: statusAlert.type === 'success' ? 'var(--accent-glow, var(--accent))' : statusAlert.type === 'warning' ? 'var(--warning-ink)' : 'var(--danger-ink)',
            border: `1px solid ${statusAlert.type === 'success' ? 'var(--accent)' : statusAlert.type === 'warning' ? '#f59e0b' : '#ef4444'}`
          }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
              {statusAlert.type === 'success' ? <CheckCircle2 size={16} /> : <AlertCircle size={16} />}
              <span>{statusAlert.message}</span>
            </div>
            <button
              onClick={() => setStatusAlert(null)}
              style={{ background: 'transparent', border: 'none', color: 'inherit', padding: '2px', cursor: 'pointer' }}
            >
              <X size={15} />
            </button>
          </div>
        )}

        {/* Hero Interactive Stat Overview Cards */}
        <div style={{
          display: 'grid',
          gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))',
          gap: '14px'
        }}>
          {/* Card 1: Programmes */}
          <div
            onClick={() => { setViewMode('split'); handleTabChange('program'); }}
            style={{
              background: 'var(--panel)',
              border: (activeTab === 'program' && viewMode === 'split') ? '2px solid var(--accent)' : '1px solid var(--line)',
              borderRadius: '10px',
              padding: '14px 18px',
              cursor: 'pointer',
              boxShadow: '0 2px 8px rgba(0,0,0,0.03)',
              transition: 'all 0.15s ease'
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ padding: '8px', borderRadius: '8px', background: 'rgba(5, 150, 105, 0.12)', color: '#059669', display: 'flex' }}>
                <BookOpen size={18} />
              </div>
              <span style={{ fontSize: '10.5px', fontWeight: 700, textTransform: 'uppercase', color: '#059669', background: 'rgba(5, 150, 105, 0.1)', padding: '2px 8px', borderRadius: '10px' }}>
                Active Master
              </span>
            </div>
            <div style={{ marginTop: '10px' }}>
              <p style={{ margin: 0, fontSize: '11px', fontWeight: 600, color: 'var(--muted)', textTransform: 'uppercase', letterSpacing: '0.4px' }}>Programmes</p>
              <h3 style={{ margin: '4px 0 2px 0', fontSize: '22px', fontWeight: 800 }}>{(lookups.program || []).length}</h3>
              <p style={{ margin: 0, fontSize: '11.5px', color: 'var(--muted)' }}>Reference ↔ Code ↔ WF ID</p>
            </div>
          </div>

          {/* Card 2: Colleges */}
          <div
            onClick={() => { setViewMode('split'); handleTabChange('college'); }}
            style={{
              background: 'var(--panel)',
              border: (activeTab === 'college' && viewMode === 'split') ? '2px solid #4f46e5' : '1px solid var(--line)',
              borderRadius: '10px',
              padding: '14px 18px',
              cursor: 'pointer',
              boxShadow: '0 2px 8px rgba(0,0,0,0.03)',
              transition: 'all 0.15s ease'
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ padding: '8px', borderRadius: '8px', background: 'rgba(79, 70, 229, 0.12)', color: '#4f46e5', display: 'flex' }}>
                <Building2 size={18} />
              </div>
              <span style={{ fontSize: '10.5px', fontWeight: 700, textTransform: 'uppercase', color: '#4f46e5', background: 'rgba(79, 70, 229, 0.1)', padding: '2px 8px', borderRadius: '10px' }}>
                Active Master
              </span>
            </div>
            <div style={{ marginTop: '10px' }}>
              <p style={{ margin: 0, fontSize: '11px', fontWeight: 600, color: 'var(--muted)', textTransform: 'uppercase', letterSpacing: '0.4px' }}>Colleges &amp; Campuses</p>
              <h3 style={{ margin: '4px 0 2px 0', fontSize: '22px', fontWeight: 800 }}>{(lookups.college || []).length}</h3>
              <p style={{ margin: 0, fontSize: '11.5px', color: 'var(--muted)' }}>ID ↔ Code ↔ Campus Name</p>
            </div>
          </div>

          {/* Card 3: College Email Directory */}
          <div
            onClick={() => setViewMode('email_directory')}
            style={{
              background: 'var(--panel)',
              border: viewMode === 'email_directory' ? '2px solid #0284c7' : '1px solid var(--line)',
              borderRadius: '10px',
              padding: '14px 18px',
              cursor: 'pointer',
              boxShadow: '0 2px 8px rgba(0,0,0,0.03)',
              transition: 'all 0.15s ease'
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ padding: '8px', borderRadius: '8px', background: 'rgba(2, 132, 199, 0.12)', color: '#0284c7', display: 'flex' }}>
                <Mail size={18} />
              </div>
              <span style={{ fontSize: '10.5px', fontWeight: 700, textTransform: 'uppercase', color: '#0284c7', background: 'rgba(2, 132, 199, 0.1)', padding: '2px 8px', borderRadius: '10px' }}>
                Email Directory
              </span>
            </div>
            <div style={{ marginTop: '10px' }}>
              <p style={{ margin: 0, fontSize: '11px', fontWeight: 600, color: 'var(--muted)', textTransform: 'uppercase', letterSpacing: '0.4px' }}>College Email Directory</p>
              <h3 style={{ margin: '4px 0 2px 0', fontSize: '22px', fontWeight: 800 }}>{emailDirectory.length}</h3>
              <p style={{ margin: 0, fontSize: '11.5px', color: 'var(--muted)' }}>Official Principals &amp; Exam Venues</p>
            </div>
          </div>

          {/* Card 3b: User Details Directory */}
          <div
            onClick={() => setViewMode('user_details')}
            style={{
              background: 'var(--panel)',
              border: viewMode === 'user_details' ? '2px solid #7c3aed' : '1px solid var(--line)',
              borderRadius: '10px',
              padding: '14px 18px',
              cursor: 'pointer',
              boxShadow: '0 2px 8px rgba(0,0,0,0.03)',
              transition: 'all 0.15s ease'
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ padding: '8px', borderRadius: '8px', background: 'rgba(124, 58, 237, 0.12)', color: '#7c3aed', display: 'flex' }}>
                <UserCheck size={18} />
              </div>
              <span style={{ fontSize: '10.5px', fontWeight: 700, textTransform: 'uppercase', color: '#7c3aed', background: 'rgba(124, 58, 237, 0.1)', padding: '2px 8px', borderRadius: '10px' }}>
                User Details
              </span>
            </div>
            <div style={{ marginTop: '10px' }}>
              <p style={{ margin: 0, fontSize: '11px', fontWeight: 600, color: 'var(--muted)', textTransform: 'uppercase', letterSpacing: '0.4px' }}>User Details Directory</p>
              <h3 style={{ margin: '4px 0 2px 0', fontSize: '22px', fontWeight: 800 }}>{userDetails.length}</h3>
              <p style={{ margin: 0, fontSize: '11.5px', color: 'var(--muted)' }}>Principals, Faculty &amp; Examiners</p>
            </div>
          </div>

          {/* Card 3c: Subject Identification */}
          <div
            onClick={() => setViewMode('subject_codes')}
            style={{
              background: 'var(--panel)',
              border: viewMode === 'subject_codes' ? '2px solid #0d9488' : '1px solid var(--line)',
              borderRadius: '10px',
              padding: '14px 18px',
              cursor: 'pointer',
              boxShadow: '0 2px 8px rgba(0,0,0,0.03)',
              transition: 'all 0.15s ease'
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ padding: '8px', borderRadius: '8px', background: 'rgba(13, 148, 136, 0.12)', color: '#0d9488', display: 'flex' }}>
                <Tag size={18} />
              </div>
              <span style={{ fontSize: '10.5px', fontWeight: 700, textTransform: 'uppercase', color: '#0d9488', background: 'rgba(13, 148, 136, 0.1)', padding: '2px 8px', borderRadius: '10px' }}>
                FYUGP Codes
              </span>
            </div>
            <div style={{ marginTop: '10px' }}>
              <p style={{ margin: 0, fontSize: '11px', fontWeight: 600, color: 'var(--muted)', textTransform: 'uppercase', letterSpacing: '0.4px' }}>Subject Identification</p>
              <h3 style={{ margin: '4px 0 2px 0', fontSize: '22px', fontWeight: 800 }}>{subjectList.length}</h3>
              <p style={{ margin: 0, fontSize: '11.5px', color: 'var(--muted)' }}>DSC Code ↔ Subject (e.g. BOT → Botany)</p>
            </div>
          </div>

          {/* Card 4: Social Quota */}
          <div
            onClick={() => { setViewMode('tabbed'); handleTabChange('caste'); }}
            style={{
              background: 'var(--panel)',
              border: (activeTab === 'caste' || activeTab === 'category') && viewMode === 'tabbed' ? '2px solid #d97706' : '1px solid var(--line)',
              borderRadius: '10px',
              padding: '14px 18px',
              cursor: 'pointer',
              boxShadow: '0 2px 8px rgba(0,0,0,0.03)',
              transition: 'all 0.15s ease'
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ padding: '8px', borderRadius: '8px', background: 'rgba(217, 119, 6, 0.12)', color: '#d97706', display: 'flex' }}>
                <Users size={18} />
              </div>
              <span style={{ fontSize: '11px', fontWeight: 700, color: 'var(--muted)' }}>
                {(lookups.caste || []).length} Castes
              </span>
            </div>
            <div style={{ marginTop: '10px' }}>
              <p style={{ margin: 0, fontSize: '11px', fontWeight: 600, color: 'var(--muted)', textTransform: 'uppercase', letterSpacing: '0.4px' }}>Social Quota</p>
              <h3 style={{ margin: '4px 0 2px 0', fontSize: '22px', fontWeight: 800 }}>
                {((lookups.caste || []).length) + ((lookups.category || []).length)}
              </h3>
              <p style={{ margin: 0, fontSize: '11.5px', color: 'var(--muted)' }}>Castes &amp; Reservation Categories</p>
            </div>
          </div>

          {/* Card 5: Geography & Boards */}
          <div
            onClick={() => { setViewMode('tabbed'); handleTabChange('state'); }}
            style={{
              background: 'var(--panel)',
              border: (activeTab === 'state' || activeTab === 'country' || activeTab === 'qualification' || activeTab === 'stream') && viewMode === 'tabbed' ? '2px solid #0284c7' : '1px solid var(--line)',
              borderRadius: '10px',
              padding: '14px 18px',
              cursor: 'pointer',
              boxShadow: '0 2px 8px rgba(0,0,0,0.03)',
              transition: 'all 0.15s ease'
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ padding: '8px', borderRadius: '8px', background: 'rgba(2, 132, 199, 0.12)', color: '#0284c7', display: 'flex' }}>
                <MapPin size={18} />
              </div>
              <span style={{ fontSize: '11px', fontWeight: 700, color: 'var(--muted)' }}>
                {(lookups.state || []).length} States
              </span>
            </div>
            <div style={{ marginTop: '10px' }}>
              <p style={{ margin: 0, fontSize: '11px', fontWeight: 600, color: 'var(--muted)', textTransform: 'uppercase', letterSpacing: '0.4px' }}>Geography &amp; Boards</p>
              <h3 style={{ margin: '4px 0 2px 0', fontSize: '22px', fontWeight: 800 }}>
                {((lookups.state || []).length) + ((lookups.country || []).length) + ((lookups.qualification || []).length) + ((lookups.stream || []).length)}
              </h3>
              <p style={{ margin: 0, fontSize: '11.5px', color: 'var(--muted)' }}>States, Boards, Streams, etc.</p>
            </div>
          </div>
        </div>

        {/* Live Lookup Resolver / Validator Sandbox */}
        <div style={{
          background: 'var(--panel)',
          border: '1px solid var(--line)',
          borderRadius: '10px',
          overflow: 'hidden',
          boxShadow: '0 2px 8px rgba(0,0,0,0.02)'
        }}>
          <div style={{
            padding: '10px 16px',
            background: 'var(--bg)',
            borderBottom: '1px solid var(--line)',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center'
          }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
              <span style={{ color: '#d97706', display: 'flex' }}><Zap size={15} /></span>
              <strong style={{ fontSize: '12px', textTransform: 'uppercase', letterSpacing: '0.4px' }}>
                Interactive String Lookup Resolver &amp; Validator
              </strong>
              <span style={{ fontSize: '11.5px', color: 'var(--muted)' }}>
                (Simulates how strings in candidate spreadsheets map to university IDs)
              </span>
            </div>
            <button
              onClick={() => setShowResolver(!showResolver)}
              style={{ background: 'transparent', border: 'none', color: 'var(--accent)', cursor: 'pointer', fontSize: '11.5px', fontWeight: 600 }}
            >
              {showResolver ? 'Hide Simulator' : 'Show Simulator'}
            </button>
          </div>

          {showResolver && (
            <div style={{ padding: '14px 18px' }}>
              <div style={{ display: 'flex', gap: '10px', alignItems: 'center', flexWrap: 'wrap' }}>
                <div style={{ position: 'relative', flex: 1, minWidth: '280px' }}>
                  <Search size={15} style={{ position: 'absolute', left: '10px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                  <input
                    type="text"
                    value={resolverInput}
                    onChange={(e) => setResolverInput(e.target.value)}
                    placeholder="Type any test raw string (e.g. 'Karnataka', 'Kannur Music', 'PFPSYGS25', 'Mukkuvan', 'HSE')..."
                    style={{
                      width: '100%',
                      padding: '8px 12px 8px 32px',
                      borderRadius: '6px',
                      border: '1px solid var(--line)',
                      background: 'var(--bg)',
                      color: 'var(--ink)',
                      fontSize: '13px',
                      outline: 'none',
                      boxSizing: 'border-box'
                    }}
                  />
                  {resolverInput && (
                    <button
                      onClick={() => setResolverInput('')}
                      style={{ position: 'absolute', right: '8px', top: '50%', transform: 'translateY(-50%)', background: 'transparent', border: 'none', color: 'var(--muted)', cursor: 'pointer' }}
                    >
                      <X size={14} />
                    </button>
                  )}
                </div>

                <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                  <span style={{ fontSize: '11px', color: 'var(--muted)', fontWeight: 600 }}>Quick:</span>
                  {['Karnataka', 'Five Year Integrated Masters Programme in Music', 'Department of Music', 'GB (Brennen)', 'Payyannur College'].map(preset => (
                    <button
                      key={preset}
                      onClick={() => setResolverInput(preset)}
                      style={{
                        padding: '4px 8px',
                        borderRadius: '4px',
                        background: 'var(--bg)',
                        color: 'var(--ink)',
                        border: '1px solid var(--line)',
                        fontSize: '11px',
                        fontWeight: 500,
                        cursor: 'pointer'
                      }}
                    >
                      {preset.length > 20 ? preset.slice(0, 18) + '...' : preset}
                    </button>
                  ))}
                </div>
              </div>

              {resolvedResult && resolverInput.trim() && (
                <div style={{
                  marginTop: '12px',
                  padding: '10px 14px',
                  borderRadius: '8px',
                  background: 'var(--bg)',
                  border: '1px solid var(--line)',
                  display: 'flex',
                  justifyContent: 'space-between',
                  alignItems: 'center',
                  flexWrap: 'wrap',
                  gap: '8px',
                  fontSize: '12.5px'
                }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                    <span style={{
                      padding: '2px 8px',
                      borderRadius: '10px',
                      fontSize: '10.5px',
                      fontWeight: 700,
                      textTransform: 'uppercase',
                      color: resolvedResult.color,
                      background: resolvedResult.bgColor,
                      border: `1px solid ${resolvedResult.color}`
                    }}>
                      {resolvedResult.entity} Match
                    </span>
                    <strong style={{ color: 'var(--ink)' }}>{resolvedResult.title}</strong>
                    {resolvedResult.code && (
                      <span style={{ fontFamily: 'monospace', fontWeight: 700, padding: '2px 6px', borderRadius: '4px', background: 'var(--panel)', border: '1px solid var(--line)' }}>
                        Code: {resolvedResult.code}
                      </span>
                    )}
                    {resolvedResult.id && resolvedResult.id !== 'N/A' && (
                      <span style={{ fontFamily: 'monospace', fontWeight: 700, padding: '2px 6px', borderRadius: '4px', background: 'var(--panel)', border: '1px solid var(--line)' }}>
                        ID: {resolvedResult.id}
                      </span>
                    )}
                    {resolvedResult.officialEmail && (
                      <a
                        href={`mailto:${resolvedResult.officialEmail}`}
                        style={{
                          display: 'inline-flex',
                          alignItems: 'center',
                          gap: '4px',
                          padding: '2px 8px',
                          borderRadius: '4px',
                          background: 'rgba(2, 132, 199, 0.1)',
                          color: '#0284c7',
                          border: '1px solid rgba(2, 132, 199, 0.3)',
                          fontFamily: 'monospace',
                          fontSize: '11px',
                          fontWeight: 600,
                          textDecoration: 'none'
                        }}
                        title="Official Verified College Email"
                      >
                        <Mail size={12} /> {resolvedResult.officialEmail}
                      </a>
                    )}
                  </div>

                  <div style={{ display: 'flex', alignItems: 'center', gap: '8px', color: 'var(--muted)', fontSize: '11.5px' }}>
                    <span style={{ color: resolvedResult.color, fontWeight: 600, display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                      <CheckCircle2 size={13} /> {resolvedResult.matchType} ({resolvedResult.confidence})
                    </span>
                    {resolvedResult.tabKey === 'email_directory' ? (
                      <button
                        onClick={() => {
                          setViewMode('email_directory');
                          setEmailSearch(resolvedResult.code || resolvedResult.title);
                        }}
                        style={{
                          background: 'transparent',
                          border: 'none',
                          color: '#0284c7',
                          fontSize: '11.5px',
                          fontWeight: 600,
                          cursor: 'pointer',
                          display: 'inline-flex',
                          alignItems: 'center',
                          gap: '3px'
                        }}
                      >
                        View in Email Directory <ExternalLink size={12} />
                      </button>
                    ) : resolvedResult.tabKey === 'user_details' ? (
                      <button
                        onClick={() => {
                          setViewMode('user_details');
                          setUserSearch(resolvedResult.id !== '-' ? resolvedResult.id : resolvedResult.title);
                          setUserPage(0);
                        }}
                        style={{
                          background: 'transparent',
                          border: 'none',
                          color: '#7c3aed',
                          fontSize: '11.5px',
                          fontWeight: 600,
                          cursor: 'pointer',
                          display: 'inline-flex',
                          alignItems: 'center',
                          gap: '3px'
                        }}
                      >
                        View in User Details <ExternalLink size={12} />
                      </button>
                    ) : resolvedResult.tabKey && (
                      <button
                        onClick={() => {
                          setViewMode('tabbed');
                          handleTabChange(resolvedResult.tabKey);
                          setSearchQuery(resolvedResult.title);
                        }}
                        style={{
                          background: 'transparent',
                          border: 'none',
                          color: 'var(--accent)',
                          fontSize: '11.5px',
                          fontWeight: 600,
                          cursor: 'pointer',
                          display: 'inline-flex',
                          alignItems: 'center',
                          gap: '3px'
                        }}
                      >
                        Find in Directory <ExternalLink size={12} />
                      </button>
                    )}
                  </div>
                </div>
              )}
            </div>
          )}
        </div>

        {/* View Mode 1: DUAL SIDE-BY-SIDE VIEW (Programme & College) */}
        {viewMode === 'split' && (
          <div style={{
            display: 'grid',
            gridTemplateColumns: 'repeat(auto-fit, minmax(480px, 1fr))',
            gap: '16px',
            alignItems: 'start'
          }}>
            {/* Left Pane: Programme Master */}
            <div style={{
              background: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '10px',
              overflow: 'hidden',
              boxShadow: '0 2px 8px rgba(0,0,0,0.02)',
              display: 'flex',
              flexDirection: 'column'
            }}>
              {/* Header */}
              <div style={{
                padding: '12px 16px',
                background: 'var(--bg)',
                borderBottom: '1px solid var(--line)',
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center'
              }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <div style={{ color: '#059669', display: 'flex' }}><BookOpen size={16} /></div>
                  <h2 style={{ fontSize: '13.5px', fontWeight: 700, margin: 0 }}>
                    Programme Master Directory
                    <span style={{ marginLeft: '8px', fontSize: '11px', background: 'rgba(5, 150, 105, 0.1)', color: '#059669', padding: '1px 6px', borderRadius: '10px' }}>
                      {(lookups.program || []).length}
                    </span>
                  </h2>
                </div>
                <button
                  onClick={handleOpenAddProgram}
                  style={{
                    padding: '4px 10px',
                    borderRadius: '5px',
                    background: 'var(--accent)',
                    color: '#fff',
                    border: 'none',
                    fontSize: '11.5px',
                    fontWeight: 600,
                    cursor: 'pointer',
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '4px'
                  }}
                >
                  <Plus size={13} /> Add
                </button>
              </div>

              {/* Search & Admission Year Filter */}
              <div style={{ padding: '8px 12px', borderBottom: '1px solid var(--line)', display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                <div style={{ position: 'relative', flex: 1, minWidth: '180px' }}>
                  <Search size={13} style={{ position: 'absolute', left: '8px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                  <input
                    type="text"
                    value={progSearch}
                    onChange={(e) => { setProgSearch(e.target.value); setProgPage(0); }}
                    placeholder="Search programmes by name, year, code (PF...), or workflow ID..."
                    style={{ width: '100%', padding: '6px 8px 6px 26px', fontSize: '12px', border: '1px solid var(--line)', borderRadius: '4px', background: 'var(--bg)', color: 'var(--ink)', boxSizing: 'border-box' }}
                  />
                  {progSearch && (
                    <button onClick={() => setProgSearch('')} style={{ position: 'absolute', right: '6px', top: '50%', transform: 'translateY(-50%)', background: 'transparent', border: 'none', cursor: 'pointer' }}>
                      <X size={12} />
                    </button>
                  )}
                </div>
                <select
                  value={progYearFilter}
                  onChange={(e) => { setProgYearFilter(e.target.value); setProgPage(0); }}
                  title="Filter by Admission Year"
                  style={{ padding: '6px 8px', fontSize: '11.5px', fontWeight: 600, border: '1px solid var(--line)', borderRadius: '4px', background: 'var(--bg)', color: 'var(--ink)' }}
                >
                  <option value="all">All Adm. Years</option>
                  {admissionYearsList.map(y => (
                    <option key={y} value={y}>Adm {y}</option>
                  ))}
                </select>
                <span style={{ fontSize: '11px', color: 'var(--muted)' }}>{dualProgList.length} items</span>
              </div>

              {/* Table */}
              <div style={{ overflowX: 'auto', minHeight: '380px' }}>
                <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px', textAlign: 'left' }}>
                  <thead>
                    <tr style={{ background: 'var(--bg)', borderBottom: '1px solid var(--line)', color: 'var(--muted)', fontSize: '11px', textTransform: 'uppercase' }}>
                      <th style={{ padding: '8px 10px', width: '30px', textAlign: 'center' }}>#</th>
                      <th style={{ padding: '8px 10px' }}>Admission Portal / Our Portal / Terms</th>
                      <th style={{ padding: '8px 10px', width: '100px' }}>Code</th>
                      <th style={{ padding: '8px 10px', width: '80px' }}>WF ID</th>
                      <th style={{ padding: '8px 10px', width: '60px', textAlign: 'right' }}>Act</th>
                    </tr>
                  </thead>
                  <tbody>
                    {dualPaginatedProgs.map((item, idx) => {
                      const rowNum = progPage * dualPageSize + idx + 1;
                      return (
                        <tr key={idx} style={{ borderBottom: '1px solid var(--line)', background: 'transparent' }}>
                          <td style={{ padding: '8px 10px', textAlign: 'center', color: 'var(--muted)', fontFamily: 'monospace', fontSize: '11px' }}>
                            {rowNum}
                          </td>
                          <td style={{ padding: '8px 10px' }}>
                            {renderProgramDetailsCell(item, `dual_${rowNum}_${item.pgmName}`, true)}
                          </td>
                          <td style={{ padding: '8px 10px' }}>
                            <button
                              onClick={() => handleCopy(item.code, `prog_c_${idx}`)}
                              style={{
                                padding: '2px 6px',
                                borderRadius: '4px',
                                background: 'rgba(5, 150, 105, 0.1)',
                                color: '#059669',
                                border: '1px solid rgba(5, 150, 105, 0.25)',
                                fontFamily: 'monospace',
                                fontSize: '11px',
                                fontWeight: 700,
                                cursor: 'pointer',
                                display: 'inline-flex',
                                alignItems: 'center',
                                gap: '4px'
                              }}
                            >
                              {copiedKey === `prog_c_${idx}` ? <CheckCheck size={12} /> : <Copy size={11} opacity={0.6} />}
                              {item.code}
                            </button>
                          </td>
                          <td style={{ padding: '8px 10px' }}>
                            <button
                              onClick={() => handleCopy(item.workflowId, `prog_w_${idx}`)}
                              style={{
                                padding: '2px 6px',
                                borderRadius: '4px',
                                background: 'var(--bg)',
                                color: 'var(--ink)',
                                border: '1px solid var(--line)',
                                fontFamily: 'monospace',
                                fontSize: '11px',
                                fontWeight: 700,
                                cursor: 'pointer',
                                display: 'inline-flex',
                                alignItems: 'center',
                                gap: '4px'
                              }}
                            >
                              {copiedKey === `prog_w_${idx}` ? <CheckCheck size={12} /> : <Copy size={11} opacity={0.6} />}
                              {item.workflowId}
                            </button>
                          </td>
                          <td style={{ padding: '8px 10px', textAlign: 'right' }}>
                            <div style={{ display: 'flex', gap: '4px', justifyContent: 'flex-end', alignItems: 'center' }}>
                              <button
                                onClick={() => handleOpenCloneYearProgram(item)}
                                title="Add another Admission Year for this programme"
                                style={{
                                  padding: '2px 5px',
                                  fontSize: '10px',
                                  fontWeight: 700,
                                  background: 'rgba(217, 119, 6, 0.1)',
                                  color: 'var(--warning-ink)',
                                  border: '1px solid rgba(217, 119, 6, 0.3)',
                                  borderRadius: '4px',
                                  cursor: 'pointer',
                                  whiteSpace: 'nowrap'
                                }}
                              >
                                +Yr
                              </button>
                              <button onClick={() => handleStartEdit(item, 'program')} title="Edit programme & terms" style={{ padding: '4px', background: 'transparent', border: 'none', color: 'var(--muted)', cursor: 'pointer' }}><Edit2 size={12} /></button>
                              <button onClick={() => handleDelete(item, 'program')} title="Delete programme" style={{ padding: '4px', background: 'transparent', border: 'none', color: '#dc2626', cursor: 'pointer' }}><Trash2 size={12} /></button>
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              {/* Pagination */}
              {dualProgList.length > dualPageSize && (
                <div style={{ padding: '8px 12px', borderTop: '1px solid var(--line)', background: 'var(--bg)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '11.5px', color: 'var(--muted)' }}>
                  <span>Page {progPage + 1} of {Math.ceil(dualProgList.length / dualPageSize)}</span>
                  <div style={{ display: 'flex', gap: '4px' }}>
                    <button onClick={() => setProgPage(p => Math.max(0, p - 1))} disabled={progPage === 0} style={{ padding: '3px 8px', fontSize: '11px', borderRadius: '4px', background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)' }}>Prev</button>
                    <button onClick={() => setProgPage(p => Math.min(Math.ceil(dualProgList.length / dualPageSize) - 1, p + 1))} disabled={progPage >= Math.ceil(dualProgList.length / dualPageSize) - 1} style={{ padding: '3px 8px', fontSize: '11px', borderRadius: '4px', background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)' }}>Next</button>
                  </div>
                </div>
              )}
            </div>

            {/* Right Pane: College Master */}
            <div style={{
              background: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '10px',
              overflow: 'hidden',
              boxShadow: '0 2px 8px rgba(0,0,0,0.02)',
              display: 'flex',
              flexDirection: 'column'
            }}>
              {/* Header */}
              <div style={{
                padding: '12px 16px',
                background: 'var(--bg)',
                borderBottom: '1px solid var(--line)',
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center'
              }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <div style={{ color: '#4f46e5', display: 'flex' }}><Building2 size={16} /></div>
                  <h2 style={{ fontSize: '13.5px', fontWeight: 700, margin: 0 }}>
                    College Master Directory
                    <span style={{ marginLeft: '8px', fontSize: '11px', background: 'rgba(79, 70, 229, 0.1)', color: '#4f46e5', padding: '1px 6px', borderRadius: '10px' }}>
                      {(lookups.college || []).length}
                    </span>
                  </h2>
                </div>
                <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                  <button
                    onClick={() => setViewMode('email_directory')}
                    style={{
                      padding: '4px 8px',
                      borderRadius: '5px',
                      background: 'rgba(2, 132, 199, 0.1)',
                      color: '#0284c7',
                      border: '1px solid rgba(2, 132, 199, 0.25)',
                      fontSize: '11.5px',
                      fontWeight: 600,
                      cursor: 'pointer',
                      display: 'inline-flex',
                      alignItems: 'center',
                      gap: '4px'
                    }}
                    title="View full Kannur University College Email Directory"
                  >
                    <Mail size={12} /> Email Directory ({emailDirectory.length})
                  </button>
                  <button
                    onClick={() => { handleTabChange('college'); setViewMode('tabbed'); setIsAddFormOpen(true); }}
                    style={{
                      padding: '4px 10px',
                      borderRadius: '5px',
                      background: '#4f46e5',
                      color: '#fff',
                      border: 'none',
                      fontSize: '11.5px',
                      fontWeight: 600,
                      cursor: 'pointer',
                      display: 'inline-flex',
                      alignItems: 'center',
                      gap: '4px'
                    }}
                  >
                    <Plus size={13} /> Add
                  </button>
                </div>
              </div>

              {/* Search */}
              <div style={{ padding: '8px 12px', borderBottom: '1px solid var(--line)', display: 'flex', alignItems: 'center', gap: '8px' }}>
                <div style={{ position: 'relative', flex: 1 }}>
                  <Search size={13} style={{ position: 'absolute', left: '8px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                  <input
                    type="text"
                    value={clgSearch}
                    onChange={(e) => { setClgSearch(e.target.value); setClgPage(0); }}
                    placeholder="Search colleges by name, ID (e.g. 127, 435), or campus..."
                    style={{ width: '100%', padding: '6px 8px 6px 26px', fontSize: '12px', border: '1px solid var(--line)', borderRadius: '4px', background: 'var(--bg)', color: 'var(--ink)' }}
                  />
                  {clgSearch && (
                    <button onClick={() => setClgSearch('')} style={{ position: 'absolute', right: '6px', top: '50%', transform: 'translateY(-50%)', background: 'transparent', border: 'none', cursor: 'pointer' }}>
                      <X size={12} />
                    </button>
                  )}
                </div>
                <span style={{ fontSize: '11px', color: 'var(--muted)' }}>{dualClgList.length} items</span>
              </div>

              {/* Table */}
              <div style={{ overflowX: 'auto', minHeight: '380px' }}>
                <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px', textAlign: 'left' }}>
                  <thead>
                    <tr style={{ background: 'var(--bg)', borderBottom: '1px solid var(--line)', color: 'var(--muted)', fontSize: '11px', textTransform: 'uppercase' }}>
                      <th style={{ padding: '8px 10px', width: '30px', textAlign: 'center' }}>#</th>
                      <th style={{ padding: '8px 10px', width: '80px' }}>ID</th>
                      <th style={{ padding: '8px 10px', width: '80px' }}>Code</th>
                      <th style={{ padding: '8px 10px' }}>College Name &amp; Address / Campus</th>
                      <th style={{ padding: '8px 10px', width: '60px', textAlign: 'right' }}>Act</th>
                    </tr>
                  </thead>
                  <tbody>
                    {dualPaginatedColleges.map((item, idx) => {
                      const isEditing = editingTargetTab === 'college' && editingIdx === (lookups.college || []).indexOf(item);
                      const resolvedEmail = resolveCollegeEmail(item.code, item.name || item.clgRef, emailDirectory);
                      return (
                        <tr key={idx} style={{ borderBottom: '1px solid var(--line)', background: isEditing ? 'rgba(217, 119, 6, 0.08)' : 'transparent' }}>
                          <td style={{ padding: '8px 10px', textAlign: 'center', color: 'var(--muted)', fontFamily: 'monospace', fontSize: '11px' }}>
                            {clgPage * dualPageSize + idx + 1}
                          </td>
                          <td style={{ padding: '8px 10px' }}>
                            {isEditing ? (
                              <input type="text" value={editClgId} onChange={(e) => setEditClgId(e.target.value)} style={{ width: '100%', padding: '4px', fontSize: '11.5px', fontFamily: 'monospace' }} />
                            ) : (
                              <button
                                onClick={() => handleCopy(item.id, `clg_id_${idx}`)}
                                style={{
                                  padding: '2px 6px',
                                  borderRadius: '4px',
                                  background: 'rgba(79, 70, 229, 0.1)',
                                  color: '#4f46e5',
                                  border: '1px solid rgba(79, 70, 229, 0.25)',
                                  fontFamily: 'monospace',
                                  fontSize: '11px',
                                  fontWeight: 700,
                                  cursor: 'pointer',
                                  display: 'inline-flex',
                                  alignItems: 'center',
                                  gap: '4px'
                                }}
                              >
                                {copiedKey === `clg_id_${idx}` ? <CheckCheck size={12} /> : <Copy size={11} opacity={0.6} />}
                                {item.id}
                              </button>
                            )}
                          </td>
                          <td style={{ padding: '8px 10px', fontFamily: 'monospace', color: 'var(--muted)' }}>
                            {isEditing ? (
                              <input type="text" value={editClgCode} onChange={(e) => setEditClgCode(e.target.value)} style={{ width: '100%', padding: '4px', fontSize: '11.5px', fontFamily: 'monospace' }} />
                            ) : (
                              item.code
                            )}
                          </td>
                          <td style={{ padding: '8px 10px', fontWeight: 600 }}>
                            {isEditing ? (
                              <div style={{ display: 'flex', flexDirection: 'column', gap: '5px' }}>
                                <div>
                                  <div style={{ fontSize: '10px', fontWeight: 700, color: 'var(--muted)', marginBottom: '2px' }}>College Name</div>
                                  <input
                                    type="text"
                                    value={editClgName}
                                    onChange={(e) => setEditClgName(e.target.value)}
                                    placeholder="College Name..."
                                    style={{ width: '100%', padding: '4px 6px', fontSize: '11.5px', boxSizing: 'border-box' }}
                                  />
                                </div>
                                <div>
                                  <div style={{ fontSize: '10px', fontWeight: 700, color: 'var(--muted)', marginBottom: '2px' }}>Address / Campus (CLG Name)</div>
                                  <input
                                    type="text"
                                    value={editClgRef}
                                    onChange={(e) => setEditClgRef(e.target.value)}
                                    placeholder="Enter college address / campus..."
                                    style={{ width: '100%', padding: '4px 6px', fontSize: '11px', boxSizing: 'border-box' }}
                                  />
                                </div>
                              </div>
                            ) : (
                              <div>
                                <span>{item.name}</span>
                                {item.clgRef && (
                                  <div style={{ fontSize: '10.5px', color: 'var(--muted)', fontWeight: 400, marginTop: '2px' }}>
                                    <span style={{ fontWeight: 600 }}>Address:</span> {item.clgRef}
                                  </div>
                                )}
                                {resolvedEmail ? (
                                  <div style={{ marginTop: '4px', display: 'flex', alignItems: 'center', gap: '4px' }}>
                                    <a
                                      href={`mailto:${resolvedEmail}`}
                                      style={{
                                        display: 'inline-flex',
                                        alignItems: 'center',
                                        gap: '3px',
                                        fontSize: '10.5px',
                                        fontFamily: 'monospace',
                                        color: '#0284c7',
                                        background: 'rgba(2, 132, 199, 0.08)',
                                        padding: '1px 5px',
                                        borderRadius: '3px',
                                        border: '1px solid rgba(2, 132, 199, 0.2)',
                                        textDecoration: 'none'
                                      }}
                                      title="Official Verified College Email"
                                    >
                                      <Mail size={10} /> {resolvedEmail}
                                    </a>
                                    <button
                                      onClick={() => handleCopy(resolvedEmail, `clg_em_${idx}`)}
                                      style={{ background: 'transparent', border: 'none', padding: '1px', cursor: 'pointer', color: 'var(--muted)', display: 'flex' }}
                                      title="Copy email"
                                    >
                                      {copiedKey === `clg_em_${idx}` ? <CheckCheck size={11} color="var(--accent)" /> : <Copy size={11} />}
                                    </button>
                                  </div>
                                ) : (
                                  <button
                                    onClick={() => handleOpenAddEmail({ code: item.code, name: item.name })}
                                    style={{
                                      marginTop: '4px',
                                      display: 'inline-flex',
                                      alignItems: 'center',
                                      gap: '3px',
                                      fontSize: '10px',
                                      color: 'var(--muted)',
                                      background: 'transparent',
                                      border: '1px dashed var(--line)',
                                      padding: '1px 5px',
                                      borderRadius: '3px',
                                      cursor: 'pointer'
                                    }}
                                  >
                                    <Plus size={10} /> Link Email
                                  </button>
                                )}
                              </div>
                            )}
                          </td>
                          <td style={{ padding: '8px 10px', textAlign: 'right' }}>
                            <div style={{ display: 'flex', gap: '4px', justifyContent: 'flex-end' }}>
                              {isEditing ? (
                                <>
                                  <button onClick={() => handleSaveEdit('college')} style={{ padding: '4px', background: '#4f46e5', color: '#fff', border: 'none', borderRadius: '4px', cursor: 'pointer' }}><Check size={12} /></button>
                                  <button onClick={() => { setEditingIdx(null); setEditingTargetTab(null); }} style={{ padding: '4px', background: 'var(--bg)', color: 'var(--muted)', border: '1px solid var(--line)', borderRadius: '4px', cursor: 'pointer' }}><X size={12} /></button>
                                </>
                              ) : (
                                <>
                                  <button onClick={() => handleStartEdit(item, 'college')} style={{ padding: '4px', background: 'transparent', border: 'none', color: 'var(--muted)', cursor: 'pointer' }}><Edit2 size={12} /></button>
                                  <button onClick={() => handleDelete(item, 'college')} style={{ padding: '4px', background: 'transparent', border: 'none', color: '#dc2626', cursor: 'pointer' }}><Trash2 size={12} /></button>
                                </>
                              )}
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              {/* Pagination */}
              {dualClgList.length > dualPageSize && (
                <div style={{ padding: '8px 12px', borderTop: '1px solid var(--line)', background: 'var(--bg)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '11.5px', color: 'var(--muted)' }}>
                  <span>Page {clgPage + 1} of {Math.ceil(dualClgList.length / dualPageSize)}</span>
                  <div style={{ display: 'flex', gap: '4px' }}>
                    <button onClick={() => setClgPage(p => Math.max(0, p - 1))} disabled={clgPage === 0} style={{ padding: '3px 8px', fontSize: '11px', borderRadius: '4px', background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)' }}>Prev</button>
                    <button onClick={() => setClgPage(p => Math.min(Math.ceil(dualClgList.length / dualPageSize) - 1, p + 1))} disabled={clgPage >= Math.ceil(dualClgList.length / dualPageSize) - 1} style={{ padding: '3px 8px', fontSize: '11px', borderRadius: '4px', background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)' }}>Next</button>
                  </div>
                </div>
              )}
            </div>
          </div>
        )}

        {/* View Mode 2: KANNUR UNIVERSITY COLLEGE EMAIL DIRECTORY */}
        {viewMode === 'email_directory' && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
            {/* Header Banner */}
            <div style={{
              background: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '10px',
              padding: '16px 20px',
              boxShadow: '0 2px 8px rgba(0,0,0,0.02)',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              flexWrap: 'wrap',
              gap: '12px'
            }}>
              <div>
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <div style={{ padding: '6px', borderRadius: '6px', background: 'rgba(2, 132, 199, 0.12)', color: '#0284c7', display: 'flex' }}>
                    <Mail size={18} />
                  </div>
                  <h2 style={{ fontSize: '16px', fontWeight: 800, margin: 0, color: 'var(--ink)' }}>
                    Kannur University College Email Directory
                  </h2>
                  <span style={{ fontSize: '11px', background: 'rgba(2, 132, 199, 0.1)', color: '#0284c7', border: '1px solid rgba(2, 132, 199, 0.25)', padding: '2px 8px', borderRadius: '12px', fontWeight: 700 }}>
                    {emailDirectory.length} Verified Institutions
                  </span>
                </div>
                <p style={{ margin: '6px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                  Official verified directory of principal, administrative, and examination venue email addresses across all affiliated colleges and university departments.
                </p>
              </div>

              {/* Action Buttons */}
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                <button
                  onClick={handleCopyAllEmails}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    padding: '6px 12px',
                    borderRadius: '6px',
                    background: '#0284c7',
                    color: '#fff',
                    fontSize: '12px',
                    fontWeight: 600,
                    border: 'none',
                    cursor: 'pointer',
                    boxShadow: '0 1px 3px rgba(2, 132, 199, 0.3)'
                  }}
                  title="Copy all college emails separated by semicolons for Gmail/Outlook BCC"
                >
                  <Copy size={13} /> Copy All College Emails ({emailDirectory.length})
                </button>

                <button
                  onClick={() => handleDownloadTabTemplate('email_directory')}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    padding: '6px 12px',
                    borderRadius: '6px',
                    background: 'var(--bg)',
                    color: 'var(--ink)',
                    fontSize: '12px',
                    fontWeight: 600,
                    border: '1px solid var(--line)',
                    cursor: 'pointer'
                  }}
                  title="Download guided Email Directory template with 3 sample rows and Instructions_Guide"
                >
                  <FileSpreadsheet size={13} color="#0284c7" /> Email Template (.xlsx)
                </button>

                <button
                  onClick={() => handleOpenAddEmail()}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    padding: '6px 12px',
                    borderRadius: '6px',
                    background: 'var(--accent)',
                    color: '#fff',
                    fontSize: '12px',
                    fontWeight: 600,
                    border: 'none',
                    cursor: 'pointer'
                  }}
                >
                  <Plus size={13} /> Add College Email
                </button>

                <button
                  onClick={handleExportCollegeEmailsToExcel}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    padding: '6px 12px',
                    borderRadius: '6px',
                    background: 'var(--bg)',
                    color: 'var(--ink)',
                    fontSize: '12px',
                    fontWeight: 600,
                    border: '1px solid var(--line)',
                    cursor: 'pointer'
                  }}
                >
                  <Download size={13} /> Export Directory (.xlsx)
                </button>

                <button
                  onClick={handleResetEmailDirectory}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    padding: '6px 10px',
                    borderRadius: '6px',
                    background: 'var(--bg)',
                    color: 'var(--muted)',
                    fontSize: '12px',
                    fontWeight: 600,
                    border: '1px solid var(--line)',
                    cursor: 'pointer'
                  }}
                  title="Reset to 94 official Kannur University defaults"
                >
                  <RotateCcw size={13} /> Reset Defaults
                </button>
              </div>
            </div>

            {/* Filter & Search Toolbar */}
            <div style={{
              background: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '10px',
              padding: '12px 16px',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              flexWrap: 'wrap',
              gap: '12px'
            }}>
              {/* Search */}
              <div style={{ position: 'relative', flex: 1, minWidth: '280px' }}>
                <Search size={14} style={{ position: 'absolute', left: '10px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                <input
                  type="text"
                  value={emailSearch}
                  onChange={(e) => { setEmailSearch(e.target.value); setEmailPage(0); }}
                  placeholder="Search by College Code (e.g. GB, GK, PP), College Name, or Email Address..."
                  style={{
                    width: '100%',
                    padding: '7px 10px 7px 32px',
                    borderRadius: '6px',
                    border: '1px solid var(--line)',
                    background: 'var(--bg)',
                    color: 'var(--ink)',
                    fontSize: '12.5px',
                    outline: 'none',
                    boxSizing: 'border-box'
                  }}
                />
                {emailSearch && (
                  <button
                    onClick={() => setEmailSearch('')}
                    style={{ position: 'absolute', right: '8px', top: '50%', transform: 'translateY(-50%)', background: 'transparent', border: 'none', color: 'var(--muted)', cursor: 'pointer' }}
                  >
                    <X size={13} />
                  </button>
                )}
              </div>

              {/* Filter Pills */}
              <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                <span style={{ fontSize: '11px', color: 'var(--muted)', fontWeight: 600 }}>Filter:</span>
                {[
                  { id: 'all', label: `All (${emailDirectory.length})` },
                  { id: 'govt', label: 'Govt Colleges' },
                  { id: 'dept', label: 'University Depts (@kannuruniv)' },
                  { id: 'gmail', label: 'Gmail Domain (@gmail)' }
                ].map(chip => (
                  <button
                    key={chip.id}
                    onClick={() => { setEmailFilter(chip.id); setEmailPage(0); }}
                    style={{
                      padding: '4px 10px',
                      borderRadius: '12px',
                      border: '1px solid',
                      borderColor: emailFilter === chip.id ? '#0284c7' : 'var(--line)',
                      background: emailFilter === chip.id ? 'rgba(2, 132, 199, 0.12)' : 'var(--bg)',
                      color: emailFilter === chip.id ? '#0284c7' : 'var(--muted)',
                      fontSize: '11.5px',
                      fontWeight: 600,
                      cursor: 'pointer'
                    }}
                  >
                    {chip.label}
                  </button>
                ))}
              </div>

              {/* Items Count */}
              <div style={{ fontSize: '12px', color: 'var(--muted)', fontWeight: 500 }}>
                Showing <strong>{filteredEmailDirectory.length}</strong> of {emailDirectory.length} colleges
              </div>
            </div>

            {/* Email Directory Table */}
            <div style={{
              background: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '10px',
              overflow: 'hidden',
              boxShadow: '0 2px 8px rgba(0,0,0,0.02)'
            }}>
              <div style={{ overflowX: 'auto', minHeight: '420px' }}>
                <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12.5px', textAlign: 'left' }}>
                  <thead>
                    <tr style={{ background: 'var(--bg)', borderBottom: '1px solid var(--line)', color: 'var(--muted)', fontSize: '11.5px', textTransform: 'uppercase' }}>
                      <th style={{ padding: '10px 14px', width: '40px', textAlign: 'center' }}>#</th>
                      <th style={{ padding: '10px 14px', width: '110px' }}>College Code</th>
                      <th style={{ padding: '10px 14px' }}>College / Examination Venue Name</th>
                      <th style={{ padding: '10px 14px', width: '320px' }}>Official Email Address</th>
                      <th style={{ padding: '10px 14px', width: '130px', textAlign: 'right' }}>Actions</th>
                    </tr>
                  </thead>
                  <tbody>
                    {paginatedEmailDirectory.length === 0 ? (
                      <tr>
                        <td colSpan={5} style={{ padding: '40px', textAlign: 'center', color: 'var(--muted)' }}>
                          No colleges found matching "{emailSearch}".
                        </td>
                      </tr>
                    ) : (
                      paginatedEmailDirectory.map((item, idx) => {
                        const actualIdx = emailDirectory.indexOf(item);
                        const isKannurUniv = (item.email || '').toLowerCase().includes('@kannuruniv.ac.in');
                        return (
                          <tr
                            key={idx}
                            style={{
                              borderBottom: '1px solid var(--line)',
                              transition: 'background 0.1s ease'
                            }}
                          >
                            <td style={{ padding: '10px 14px', textAlign: 'center', color: 'var(--muted)', fontFamily: 'monospace', fontSize: '11.5px' }}>
                              {emailPage * emailPageSize + idx + 1}
                            </td>
                            <td style={{ padding: '10px 14px' }}>
                              <button
                                onClick={() => handleCopy(item.code, `code_${idx}`)}
                                style={{
                                  padding: '3px 8px',
                                  borderRadius: '5px',
                                  background: 'rgba(2, 132, 199, 0.1)',
                                  color: '#0284c7',
                                  border: '1px solid rgba(2, 132, 199, 0.25)',
                                  fontFamily: 'monospace',
                                  fontSize: '11.5px',
                                  fontWeight: 700,
                                  cursor: 'pointer',
                                  display: 'inline-flex',
                                  alignItems: 'center',
                                  gap: '4px'
                                }}
                                title="Click to copy College Code"
                              >
                                {copiedKey === `code_${idx}` ? <CheckCheck size={12} /> : <Copy size={11} opacity={0.6} />}
                                {item.code}
                              </button>
                            </td>
                            <td style={{ padding: '10px 14px', fontWeight: 600, color: 'var(--ink)' }}>
                              <div>{item.name}</div>
                            </td>
                            <td style={{ padding: '10px 14px' }}>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                                <a
                                  href={`mailto:${item.email}`}
                                  style={{
                                    display: 'inline-flex',
                                    alignItems: 'center',
                                    gap: '5px',
                                    fontFamily: 'monospace',
                                    fontSize: '12px',
                                    color: isKannurUniv ? '#059669' : '#0284c7',
                                    textDecoration: 'none',
                                    fontWeight: 600,
                                    padding: '3px 8px',
                                    borderRadius: '4px',
                                    background: isKannurUniv ? 'rgba(5, 150, 105, 0.08)' : 'rgba(2, 132, 199, 0.08)',
                                    border: `1px solid ${isKannurUniv ? 'rgba(5, 150, 105, 0.25)' : 'rgba(2, 132, 199, 0.25)'}`
                                  }}
                                  title="Click to compose email"
                                >
                                  <Mail size={12} />
                                  {item.email}
                                </a>
                                <button
                                  onClick={() => handleCopy(item.email, `email_${idx}`)}
                                  style={{
                                    padding: '4px',
                                    background: 'transparent',
                                    border: 'none',
                                    color: 'var(--muted)',
                                    cursor: 'pointer',
                                    borderRadius: '4px',
                                    display: 'flex'
                                  }}
                                  title="Copy email address"
                                >
                                  {copiedKey === `email_${idx}` ? <CheckCheck size={13} color="var(--accent)" /> : <Copy size={13} />}
                                </button>
                              </div>
                            </td>
                            <td style={{ padding: '10px 14px', textAlign: 'right' }}>
                              <div style={{ display: 'flex', gap: '6px', justifyContent: 'flex-end', alignItems: 'center' }}>
                                <button
                                  onClick={() => handleOpenEditEmail(item, actualIdx)}
                                  style={{
                                    padding: '4px 8px',
                                    borderRadius: '4px',
                                    background: 'var(--bg)',
                                    border: '1px solid var(--line)',
                                    color: 'var(--ink)',
                                    cursor: 'pointer',
                                    fontSize: '11px',
                                    display: 'inline-flex',
                                    alignItems: 'center',
                                    gap: '3px'
                                  }}
                                  title="Edit College Email"
                                >
                                  <Edit2 size={12} /> Edit
                                </button>
                                <button
                                  onClick={() => handleDeleteEmail(actualIdx)}
                                  style={{
                                    padding: '4px 8px',
                                    borderRadius: '4px',
                                    background: 'var(--bg)',
                                    border: '1px solid rgba(220, 38, 38, 0.3)',
                                    color: '#dc2626',
                                    cursor: 'pointer',
                                    fontSize: '11px',
                                    display: 'inline-flex',
                                    alignItems: 'center',
                                    gap: '3px'
                                  }}
                                  title="Delete Entry"
                                >
                                  <Trash2 size={12} />
                                </button>
                              </div>
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>

              {/* Pagination Bar */}
              {filteredEmailDirectory.length > emailPageSize && (
                <div style={{
                  padding: '10px 16px',
                  borderTop: '1px solid var(--line)',
                  background: 'var(--bg)',
                  display: 'flex',
                  justifyContent: 'space-between',
                  alignItems: 'center',
                  fontSize: '12px',
                  color: 'var(--muted)'
                }}>
                  <span>Page {emailPage + 1} of {totalEmailPages}</span>
                  <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                    <button
                      onClick={() => setEmailPage(p => Math.max(0, p - 1))}
                      disabled={emailPage === 0}
                      style={{
                        padding: '4px 10px',
                        fontSize: '11.5px',
                        borderRadius: '4px',
                        background: 'var(--panel)',
                        color: 'var(--ink)',
                        border: '1px solid var(--line)',
                        cursor: emailPage === 0 ? 'not-allowed' : 'pointer'
                      }}
                    >
                      Previous
                    </button>
                    <button
                      onClick={() => setEmailPage(p => Math.min(totalEmailPages - 1, p + 1))}
                      disabled={emailPage >= totalEmailPages - 1}
                      style={{
                        padding: '4px 10px',
                        fontSize: '11.5px',
                        borderRadius: '4px',
                        background: 'var(--panel)',
                        color: 'var(--ink)',
                        border: '1px solid var(--line)',
                        cursor: emailPage >= totalEmailPages - 1 ? 'not-allowed' : 'pointer'
                      }}
                    >
                      Next
                    </button>
                  </div>
                </div>
              )}
            </div>
          </div>
        )}

        {/* View Mode 2b: USER DETAILS DIRECTORY */}
        {viewMode === 'user_details' && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
            {/* Header Banner */}
            <div style={{
              background: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '10px',
              padding: '16px 20px',
              boxShadow: '0 2px 8px rgba(0,0,0,0.02)',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              flexWrap: 'wrap',
              gap: '12px'
            }}>
              <div>
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <div style={{ padding: '6px', borderRadius: '6px', background: 'rgba(124, 58, 237, 0.12)', color: '#7c3aed', display: 'flex' }}>
                    <UserCheck size={18} />
                  </div>
                  <h2 style={{ fontSize: '16px', fontWeight: 800, margin: 0, color: 'var(--ink)' }}>
                    User Details Directory
                  </h2>
                  <span style={{ fontSize: '11px', background: 'rgba(124, 58, 237, 0.1)', color: '#7c3aed', border: '1px solid rgba(124, 58, 237, 0.25)', padding: '2px 8px', borderRadius: '12px', fontWeight: 700 }}>
                    {userDetails.length} Users Recorded
                  </span>
                </div>
                <p style={{ margin: '6px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                  Master directory of principals, HODs, nodal officers, faculty members, and examiners recorded with College Code, College Name, College District, Name, Mobile, Email, and Faculty Index.
                </p>
              </div>

              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                <button
                  onClick={handleCopyFilteredUserEmails}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    padding: '6px 12px',
                    borderRadius: '6px',
                    background: '#7c3aed',
                    color: '#fff',
                    fontSize: '12px',
                    fontWeight: 600,
                    border: 'none',
                    cursor: 'pointer'
                  }}
                >
                  <Copy size={13} /> Copy Emails ({filteredUserDetails.length})
                </button>

                <button
                  onClick={() => handleDownloadTabTemplate('user_details')}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    padding: '6px 12px',
                    borderRadius: '6px',
                    background: 'var(--bg)',
                    color: 'var(--ink)',
                    fontSize: '12px',
                    fontWeight: 600,
                    border: '1px solid var(--line)',
                    cursor: 'pointer'
                  }}
                  title="Download guided User Details template with 3 sample rows and Instructions_Guide"
                >
                  <FileSpreadsheet size={13} color="#7c3aed" /> User Template (.xlsx)
                </button>

                <button
                  onClick={handleOpenAddUser}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    padding: '6px 12px',
                    borderRadius: '6px',
                    background: 'var(--accent)',
                    color: '#fff',
                    fontSize: '12px',
                    fontWeight: 600,
                    border: 'none',
                    cursor: 'pointer'
                  }}
                >
                  <Plus size={13} /> Add User
                </button>

                <button
                  onClick={handleExportUserDetailsToExcel}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    padding: '6px 12px',
                    borderRadius: '6px',
                    background: 'var(--bg)',
                    color: 'var(--ink)',
                    fontSize: '12px',
                    fontWeight: 600,
                    border: '1px solid var(--line)',
                    cursor: 'pointer'
                  }}
                >
                  <Download size={13} /> Export User Details (.xlsx)
                </button>

                <button
                  onClick={handleDeduplicateUserDetails}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    padding: '6px 12px',
                    borderRadius: '6px',
                    background: 'var(--bg)',
                    color: '#d97706',
                    fontSize: '12px',
                    fontWeight: 600,
                    border: '1px solid rgba(217, 119, 6, 0.35)',
                    cursor: 'pointer'
                  }}
                  title="Detect and remove duplicate records, keeping Faculty Index populated rows"
                >
                  <Zap size={13} /> Remove Duplicates
                </button>

                <button
                  onClick={handleResetUserDetails}
                  disabled={userDetailsLoading}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    padding: '6px 10px',
                    borderRadius: '6px',
                    background: 'var(--bg)',
                    color: 'var(--muted)',
                    fontSize: '12px',
                    fontWeight: 600,
                    border: '1px solid var(--line)',
                    cursor: userDetailsLoading ? 'wait' : 'pointer'
                  }}
                >
                  <RotateCcw size={13} /> {userDetailsLoading ? 'Syncing...' : 'Reload Cloud'}
                </button>
              </div>
            </div>

            {/* Filter & Search Toolbar */}
            <div style={{
              background: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '10px',
              padding: '12px 16px',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              flexWrap: 'wrap',
              gap: '12px'
            }}>
              <div style={{ position: 'relative', flex: 1, minWidth: '280px' }}>
                <Search size={14} style={{ position: 'absolute', left: '10px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                <input
                  type="text"
                  value={userSearch}
                  onChange={(e) => { setUserSearch(e.target.value); setUserPage(0); }}
                  placeholder="Search by College Code, College Name, District, Name, Mobile, Email, or Faculty Index..."
                  style={{
                    width: '100%',
                    padding: '7px 10px 7px 32px',
                    borderRadius: '6px',
                    border: '1px solid var(--line)',
                    background: 'var(--bg)',
                    color: 'var(--ink)',
                    fontSize: '12.5px',
                    outline: 'none',
                    boxSizing: 'border-box'
                  }}
                />
                {userSearch && (
                  <button
                    onClick={() => { setUserSearch(''); setUserPage(0); }}
                    style={{ position: 'absolute', right: '8px', top: '50%', transform: 'translateY(-50%)', background: 'transparent', border: 'none', color: 'var(--muted)', cursor: 'pointer' }}
                  >
                    <X size={13} />
                  </button>
                )}
              </div>

              <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                <span style={{ fontSize: '11px', color: 'var(--muted)', fontWeight: 600 }}>Filter:</span>
                {[
                  { id: 'all', label: `All (${userDetails.length})` },
                  { id: 'Kannur', label: `Kannur (${userDistrictStats.kannur})` },
                  { id: 'Kasaragod', label: `Kasaragod (${userDistrictStats.kasaragod})` },
                  { id: 'Wayanad', label: `Wayanad (${userDistrictStats.wayanad})` },
                  { id: 'has_faculty_index', label: `With Faculty Index (${userDistrictStats.withIndex})` }
                ].map(chip => (
                  <button
                    key={chip.id}
                    onClick={() => { setUserDistrictFilter(chip.id); setUserPage(0); }}
                    style={{
                      padding: '4px 10px',
                      borderRadius: '12px',
                      border: '1px solid',
                      borderColor: userDistrictFilter === chip.id ? '#7c3aed' : 'var(--line)',
                      background: userDistrictFilter === chip.id ? 'rgba(124, 58, 237, 0.12)' : 'var(--bg)',
                      color: userDistrictFilter === chip.id ? '#7c3aed' : 'var(--muted)',
                      fontSize: '11.5px',
                      fontWeight: 600,
                      cursor: 'pointer'
                    }}
                  >
                    {chip.label}
                  </button>
                ))}
              </div>

              <div style={{ fontSize: '12px', color: 'var(--muted)', fontWeight: 500 }}>
                Showing <strong>{filteredUserDetails.length}</strong> of {userDetails.length} users
              </div>
            </div>

            {/* User Details Table */}
            <div style={{
              background: 'var(--panel)',
              border: '1px solid var(--line)',
              borderRadius: '10px',
              overflow: 'hidden',
              boxShadow: '0 2px 8px rgba(0,0,0,0.02)'
            }}>
              <div style={{ overflowX: 'auto', minHeight: '420px' }}>
                <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12.5px', textAlign: 'left' }}>
                  <thead>
                    <tr style={{ background: 'var(--bg)', borderBottom: '1px solid var(--line)', color: 'var(--muted)', fontSize: '11.5px', textTransform: 'uppercase' }}>
                      <th style={{ padding: '10px 12px', width: '48px', textAlign: 'center' }}>#</th>
                      <th style={{ padding: '10px 12px', width: '100px' }}>College Code</th>
                      <th style={{ padding: '10px 12px', minWidth: '210px' }}>College Name</th>
                      <th style={{ padding: '10px 12px', width: '115px' }}>College District</th>
                      <th style={{ padding: '10px 12px', minWidth: '170px' }}>Name</th>
                      <th style={{ padding: '10px 12px', width: '120px' }}>Mobile</th>
                      <th style={{ padding: '10px 12px', minWidth: '220px' }}>Email</th>
                      <th style={{ padding: '10px 12px', width: '130px' }}>Faculty Index</th>
                      <th style={{ padding: '10px 12px', width: '120px', textAlign: 'right' }}>Actions</th>
                    </tr>
                  </thead>
                  <tbody>
                    {paginatedUserDetails.length === 0 ? (
                      <tr>
                        <td colSpan={9} style={{ padding: '40px', textAlign: 'center', color: 'var(--muted)' }}>
                          No user records found matching "{userSearch}".
                        </td>
                      </tr>
                    ) : (
                      paginatedUserDetails.map((item, idx) => {
                        const actualIdx = userDetails.indexOf(item);
                        return (
                          <tr key={actualIdx !== -1 ? actualIdx : idx} style={{ borderBottom: '1px solid var(--line)' }}>
                            <td style={{ padding: '9px 12px', textAlign: 'center', color: 'var(--muted)', fontFamily: 'monospace', fontSize: '11.5px' }}>
                              {userPage * userPageSize + idx + 1}
                            </td>
                            <td style={{ padding: '9px 12px' }}>
                              {item.collegeCode ? (
                                <span style={{
                                  padding: '2px 7px',
                                  borderRadius: '4px',
                                  background: 'rgba(124, 58, 237, 0.1)',
                                  color: '#7c3aed',
                                  border: '1px solid rgba(124, 58, 237, 0.22)',
                                  fontFamily: 'monospace',
                                  fontSize: '11.5px',
                                  fontWeight: 700
                                }}>
                                  {item.collegeCode}
                                </span>
                              ) : (
                                <span style={{ color: 'var(--muted)' }}>—</span>
                              )}
                            </td>
                            <td style={{ padding: '9px 12px', fontWeight: 500, color: 'var(--ink)' }}>{item.collegeName || '—'}</td>
                            <td style={{ padding: '9px 12px', color: 'var(--muted)' }}>{item.collegeDistrict || '—'}</td>
                            <td style={{ padding: '9px 12px', fontWeight: 600, color: 'var(--ink)' }}>{item.name || '—'}</td>
                            <td style={{ padding: '9px 12px', fontFamily: 'monospace', fontSize: '12px' }}>{item.mobile || '—'}</td>
                            <td style={{ padding: '9px 12px', fontFamily: 'monospace', fontSize: '11.5px' }}>
                              {item.email ? (
                                <a href={`mailto:${item.email}`} style={{ color: '#0284c7', textDecoration: 'none', fontWeight: 600 }}>
                                  {item.email}
                                </a>
                              ) : '—'}
                            </td>
                            <td style={{ padding: '9px 12px', fontFamily: 'monospace', fontSize: '11.5px', color: item.facultyIndex ? '#059669' : 'var(--muted)', fontWeight: item.facultyIndex ? 700 : 400 }}>
                              {item.facultyIndex || '—'}
                            </td>
                            <td style={{ padding: '9px 12px', textAlign: 'right' }}>
                              <div style={{ display: 'flex', gap: '6px', justifyContent: 'flex-end', alignItems: 'center' }}>
                                <button
                                  onClick={() => handleOpenEditUser(item, actualIdx)}
                                  style={{
                                    padding: '4px 8px',
                                    borderRadius: '4px',
                                    background: 'var(--bg)',
                                    border: '1px solid var(--line)',
                                    color: 'var(--ink)',
                                    cursor: 'pointer',
                                    fontSize: '11px',
                                    display: 'inline-flex',
                                    alignItems: 'center',
                                    gap: '3px'
                                  }}
                                >
                                  <Edit2 size={12} /> Edit
                                </button>
                                <button
                                  onClick={() => handleDeleteUser(actualIdx)}
                                  style={{
                                    padding: '4px 8px',
                                    borderRadius: '4px',
                                    background: 'var(--bg)',
                                    border: '1px solid rgba(220, 38, 38, 0.3)',
                                    color: '#dc2626',
                                    cursor: 'pointer',
                                    fontSize: '11px',
                                    display: 'inline-flex',
                                    alignItems: 'center',
                                    gap: '3px'
                                  }}
                                >
                                  <Trash2 size={12} />
                                </button>
                              </div>
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>

              {/* Pagination Bar */}
              {filteredUserDetails.length > userPageSize && (
                <div style={{
                  padding: '10px 16px',
                  borderTop: '1px solid var(--line)',
                  background: 'var(--bg)',
                  display: 'flex',
                  justifyContent: 'space-between',
                  alignItems: 'center',
                  fontSize: '12px',
                  color: 'var(--muted)'
                }}>
                  <span>Page {userPage + 1} of {totalUserPages}</span>
                  <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                    <button
                      onClick={() => setUserPage(p => Math.max(0, p - 1))}
                      disabled={userPage === 0}
                      style={{
                        padding: '4px 10px',
                        fontSize: '11.5px',
                        borderRadius: '4px',
                        background: 'var(--panel)',
                        color: 'var(--ink)',
                        border: '1px solid var(--line)',
                        cursor: userPage === 0 ? 'not-allowed' : 'pointer'
                      }}
                    >
                      Previous
                    </button>
                    <button
                      onClick={() => setUserPage(p => Math.min(totalUserPages - 1, p + 1))}
                      disabled={userPage >= totalUserPages - 1}
                      style={{
                        padding: '4px 10px',
                        fontSize: '11.5px',
                        borderRadius: '4px',
                        background: 'var(--panel)',
                        color: 'var(--ink)',
                        border: '1px solid var(--line)',
                        cursor: userPage >= totalUserPages - 1 ? 'not-allowed' : 'pointer'
                      }}
                    >
                      Next
                    </button>
                  </div>
                </div>
              )}
            </div>
          </div>
        )}

        {/* View Mode 2c: SUBJECT IDENTIFICATION MASTER (DSC/DSE Subject Code -> Full Name) */}
        {viewMode === 'subject_codes' && (
          <div style={{
            background: 'var(--panel)',
            border: '1px solid var(--line)',
            borderRadius: '10px',
            overflow: 'hidden',
            boxShadow: '0 2px 8px rgba(0,0,0,0.02)',
            display: 'flex',
            flexDirection: 'column'
          }}>
            <input
              ref={subjectFileInputRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleImportSubjectsFile}
              style={{ display: 'none' }}
            />

            <div style={{
              padding: '16px 20px',
              borderBottom: '1px solid var(--line)',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              flexWrap: 'wrap',
              gap: '12px',
              background: 'rgba(13, 148, 136, 0.05)'
            }}>
              <div>
                <h2 style={{ margin: 0, fontSize: '15.5px', fontWeight: 800, display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <Tag size={17} color="#0d9488" /> Subject Identification Master ({subjectList.length})
                </h2>
                <p style={{ margin: '4px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>
                  Define course-code subject stems (e.g. <code>BOT</code> in <code>KU1DSCBOT101</code> → <strong>Botany</strong>). Used live by the Student Course Selection &amp; Mark Aggregator to identify Major &amp; Minor subjects.
                </p>
              </div>
              <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
                <button
                  type="button"
                  onClick={() => downloadGuidedExcelTemplate(SUBJECT_IDENTIFICATION_TEMPLATE_SPEC)}
                  style={{
                    display: 'inline-flex', alignItems: 'center', gap: '5px',
                    padding: '6px 11px', borderRadius: '6px', fontSize: '11.5px', fontWeight: 600,
                    background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)', cursor: 'pointer'
                  }}
                >
                  <FileSpreadsheet size={13} /> Template
                </button>
                <button
                  type="button"
                  onClick={() => subjectFileInputRef.current?.click()}
                  style={{
                    display: 'inline-flex', alignItems: 'center', gap: '5px',
                    padding: '6px 11px', borderRadius: '6px', fontSize: '11.5px', fontWeight: 600,
                    background: '#0d9488', color: '#fff', border: 'none', cursor: 'pointer'
                  }}
                >
                  <Upload size={13} /> Import Excel/CSV
                </button>
                <button
                  type="button"
                  onClick={handleExportSubjectsExcel}
                  style={{
                    display: 'inline-flex', alignItems: 'center', gap: '5px',
                    padding: '6px 11px', borderRadius: '6px', fontSize: '11.5px', fontWeight: 600,
                    background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)', cursor: 'pointer'
                  }}
                >
                  <Download size={13} /> Export Excel
                </button>
                {confirmResetSubjects ? (
                  <div style={{ display: 'inline-flex', gap: '5px', alignItems: 'center' }}>
                    <button
                      type="button"
                      onClick={handleResetSubjects}
                      style={{
                        padding: '5px 10px', borderRadius: '6px', fontSize: '11.5px', fontWeight: 700,
                        background: '#dc2626', color: '#fff', border: 'none', cursor: 'pointer'
                      }}
                    >
                      Confirm Reset
                    </button>
                    <button
                      type="button"
                      onClick={() => setConfirmResetSubjects(false)}
                      style={{
                        padding: '5px 9px', borderRadius: '6px', fontSize: '11.5px', fontWeight: 600,
                        background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)', cursor: 'pointer'
                      }}
                    >
                      Cancel
                    </button>
                  </div>
                ) : (
                  <button
                    type="button"
                    onClick={() => setConfirmResetSubjects(true)}
                    style={{
                      display: 'inline-flex', alignItems: 'center', gap: '5px',
                      padding: '6px 11px', borderRadius: '6px', fontSize: '11.5px', fontWeight: 600,
                      background: 'var(--panel)', color: 'var(--muted)', border: '1px solid var(--line)', cursor: 'pointer'
                    }}
                  >
                    <RotateCcw size={13} /> Reset Defaults
                  </button>
                )}
              </div>
            </div>

            {/* Inline Add Subject Form + Search */}
            <div style={{ padding: '14px 20px', borderBottom: '1px solid var(--line)', display: 'flex', flexDirection: 'column', gap: '12px' }}>
              <form onSubmit={handleAddSubject} style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
                <input
                  type="text"
                  placeholder="Subject Code (e.g. BOT)"
                  value={newSubjectForm.code}
                  onChange={(e) => setNewSubjectForm((p) => ({ ...p, code: e.target.value.toUpperCase() }))}
                  maxLength={10}
                  style={{
                    width: '170px', padding: '7px 10px', borderRadius: '6px',
                    border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)',
                    fontSize: '12.5px', fontFamily: 'monospace', fontWeight: 700
                  }}
                />
                <input
                  type="text"
                  placeholder="Full Subject Name (e.g. Botany)"
                  value={newSubjectForm.name}
                  onChange={(e) => setNewSubjectForm((p) => ({ ...p, name: e.target.value }))}
                  style={{
                    flex: '1 1 260px', padding: '7px 10px', borderRadius: '6px',
                    border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px'
                  }}
                />
                <input
                  type="text"
                  placeholder="Faculty / Stream (Optional)"
                  value={newSubjectForm.faculty}
                  onChange={(e) => setNewSubjectForm((p) => ({ ...p, faculty: e.target.value }))}
                  style={{
                    width: '200px', padding: '7px 10px', borderRadius: '6px',
                    border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px'
                  }}
                />
                <button
                  type="submit"
                  style={{
                    display: 'inline-flex', alignItems: 'center', gap: '5px',
                    padding: '7px 14px', borderRadius: '6px', fontSize: '12px', fontWeight: 700,
                    background: '#0d9488', color: '#fff', border: 'none', cursor: 'pointer'
                  }}
                >
                  <Plus size={14} /> Add Subject
                </button>
              </form>

              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
                <div style={{ position: 'relative', flex: '1 1 280px', maxWidth: '460px' }}>
                  <Search size={14} style={{ position: 'absolute', left: '10px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                  <input
                    type="text"
                    value={subjectSearch}
                    onChange={(e) => setSubjectSearch(e.target.value)}
                    placeholder="Search Subject Code or Name (e.g. BOT, Botany, AAM)..."
                    style={{
                      width: '100%', padding: '7px 10px 7px 32px', borderRadius: '6px',
                      border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px',
                      boxSizing: 'border-box'
                    }}
                  />
                </div>
                <span style={{ fontSize: '12px', color: 'var(--muted)', fontWeight: 600 }}>
                  Showing <strong>{filteredSubjects.length}</strong> of {subjectList.length} Subject Codes
                </span>
              </div>
            </div>

            {/* Subject Table */}
            <div style={{ overflowX: 'auto', maxHeight: '560px', overflowY: 'auto' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '12.5px' }}>
                <thead>
                  <tr style={{ background: 'var(--surface-subtle, var(--bg))', position: 'sticky', top: 0, zIndex: 2 }}>
                    <th style={{ padding: '10px 16px', borderBottom: '1px solid var(--line)', width: '150px' }}>Subject Code</th>
                    <th style={{ padding: '10px 16px', borderBottom: '1px solid var(--line)' }}>Subject Name</th>
                    <th style={{ padding: '10px 16px', borderBottom: '1px solid var(--line)', width: '210px' }}>Faculty / Stream</th>
                    <th style={{ padding: '10px 16px', borderBottom: '1px solid var(--line)', width: '170px' }}>Example Code</th>
                    <th style={{ padding: '10px 16px', borderBottom: '1px solid var(--line)', width: '130px', textAlign: 'right' }}>Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredSubjects.map((item) => {
                    const isEditing = editingSubjectCode === item.code;
                    return (
                      <tr key={item.code} style={{ borderBottom: '1px solid var(--line)' }}>
                        <td style={{ padding: '9px 16px', fontFamily: 'monospace', fontWeight: 800, color: '#0d9488' }}>
                          {isEditing ? (
                            <input
                              type="text"
                              value={editingSubjectForm.code}
                              onChange={(e) => setEditingSubjectForm((p) => ({ ...p, code: e.target.value.toUpperCase() }))}
                              style={{
                                width: '110px', padding: '4px 7px', borderRadius: '5px',
                                border: '1px solid #0d9488', background: 'var(--bg)', color: 'var(--ink)',
                                fontFamily: 'monospace', fontWeight: 700, fontSize: '12px'
                              }}
                            />
                          ) : (
                            item.code
                          )}
                        </td>
                        <td style={{ padding: '9px 16px', fontWeight: 600 }}>
                          {isEditing ? (
                            <input
                              type="text"
                              value={editingSubjectForm.name}
                              onChange={(e) => setEditingSubjectForm((p) => ({ ...p, name: e.target.value }))}
                              style={{
                                width: '100%', padding: '4px 7px', borderRadius: '5px',
                                border: '1px solid #0d9488', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12px'
                              }}
                            />
                          ) : (
                            item.name
                          )}
                        </td>
                        <td style={{ padding: '9px 16px', color: 'var(--muted)' }}>
                          {isEditing ? (
                            <input
                              type="text"
                              value={editingSubjectForm.faculty}
                              onChange={(e) => setEditingSubjectForm((p) => ({ ...p, faculty: e.target.value }))}
                              placeholder="Optional"
                              style={{
                                width: '100%', padding: '4px 7px', borderRadius: '5px',
                                border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12px'
                              }}
                            />
                          ) : (
                            item.faculty || '-'
                          )}
                        </td>
                        <td style={{ padding: '9px 16px', fontFamily: 'monospace', fontSize: '11.5px', color: 'var(--muted)' }}>
                          KU1DSC<strong>{item.code}</strong>101
                        </td>
                        <td style={{ padding: '9px 16px', textAlign: 'right' }}>
                          {isEditing ? (
                            <div style={{ display: 'inline-flex', gap: '5px' }}>
                              <button
                                type="button"
                                onClick={() => handleSaveEditSubject(item.code)}
                                title="Save"
                                style={{
                                  padding: '4px 8px', borderRadius: '5px', border: 'none',
                                  background: '#059669', color: '#fff', cursor: 'pointer', display: 'inline-flex', alignItems: 'center'
                                }}
                              >
                                <Check size={13} />
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingSubjectCode(null)}
                                title="Cancel"
                                style={{
                                  padding: '4px 8px', borderRadius: '5px', border: '1px solid var(--line)',
                                  background: 'var(--panel)', color: 'var(--muted)', cursor: 'pointer', display: 'inline-flex', alignItems: 'center'
                                }}
                              >
                                <X size={13} />
                              </button>
                            </div>
                          ) : (
                            <div style={{ display: 'inline-flex', gap: '5px' }}>
                              <button
                                type="button"
                                onClick={() => handleStartEditSubject(item)}
                                title="Edit subject"
                                style={{
                                  padding: '4px 8px', borderRadius: '5px', border: '1px solid var(--line)',
                                  background: 'var(--panel)', color: 'var(--ink)', cursor: 'pointer', display: 'inline-flex', alignItems: 'center'
                                }}
                              >
                                <Edit2 size={12} />
                              </button>
                              <button
                                type="button"
                                onClick={() => handleDeleteSubject(item.code)}
                                title="Delete subject"
                                style={{
                                  padding: '4px 8px', borderRadius: '5px', border: '1px solid var(--line)',
                                  background: 'var(--panel)', color: '#dc2626', cursor: 'pointer', display: 'inline-flex', alignItems: 'center'
                                }}
                              >
                                <Trash2 size={12} />
                              </button>
                            </div>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                  {filteredSubjects.length === 0 && (
                    <tr>
                      <td colSpan={5} style={{ padding: '28px', textAlign: 'center', color: 'var(--muted)' }}>
                        No Subject Codes matched "{subjectSearch}". Use the form above to add a new code.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* View Mode 2d: MULTI-UNIVERSITY ACADEMIC RULES & STREAMS */}
        {viewMode === 'fyugp_rules' && (
          <div style={{
            background: 'var(--panel)',
            border: '1px solid var(--line)',
            borderRadius: '10px',
            padding: '18px',
            boxShadow: '0 2px 8px rgba(0,0,0,0.02)'
          }}>
            <FyugpRulesEditor
              onSaved={(savedProfile) => {
                setStatusAlert({
                  type: 'success',
                  text: `Saved ${savedProfile?.universityName || 'university'} academic rules. Student Course Aggregator will apply them immediately.`
                });
              }}
            />
          </div>
        )}

        {/* View Mode 3: TABBED MASTER DIRECTORY (All 9 Categories) */}
        {viewMode === 'tabbed' && (
          <div style={{
            background: 'var(--panel)',
            border: '1px solid var(--line)',
            borderRadius: '10px',
            overflow: 'hidden',
            boxShadow: '0 2px 8px rgba(0,0,0,0.02)',
            display: 'flex',
            flexDirection: 'column'
          }}>
            {/* Tab Ribbon */}
            <div style={{
              display: 'flex',
              gap: '4px',
              padding: '10px 16px 0 16px',
              background: 'var(--bg)',
              borderBottom: '1px solid var(--line)',
              overflowX: 'auto'
            }}>
              {LOOKUP_TAB_CONFIG.map(tab => {
                const Icon = TAB_ICONS[tab.key] || Tag;
                const count = (lookups && Array.isArray(lookups[tab.key])) ? lookups[tab.key].length : 0;
                const isActive = activeTab === tab.key;

                return (
                  <button
                    key={tab.key}
                    onClick={() => handleTabChange(tab.key)}
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      gap: '6px',
                      padding: '8px 14px',
                      borderTopLeftRadius: '6px',
                      borderTopRightRadius: '6px',
                      border: 'none',
                      borderBottom: isActive ? '2.5px solid var(--accent)' : '2.5px solid transparent',
                      background: isActive ? 'var(--panel)' : 'transparent',
                      color: isActive ? 'var(--accent)' : 'var(--muted)',
                      fontWeight: isActive ? 700 : 500,
                      fontSize: '12px',
                      cursor: 'pointer',
                      whiteSpace: 'nowrap'
                    }}
                  >
                    <Icon size={14} />
                    <span>{tab.label}</span>
                    <span style={{
                      fontSize: '10px',
                      fontWeight: 700,
                      padding: '1px 6px',
                      borderRadius: '10px',
                      background: isActive ? 'var(--accent-soft)' : 'rgba(0,0,0,0.06)',
                      color: isActive ? 'var(--accent)' : 'var(--muted)'
                    }}>
                      {count}
                    </span>
                  </button>
                );
              })}
            </div>

            {/* Subheader: Search, Filters, Add Toggle */}
            <div style={{
              padding: '12px 16px',
              borderBottom: '1px solid var(--line)',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              flexWrap: 'wrap',
              gap: '10px'
            }}>
              <div>
                <strong style={{ fontSize: '13px' }}>{currentTabConfig.label} Directory</strong>
                <span style={{ fontSize: '11.5px', color: 'var(--muted)', marginLeft: '6px' }}>
                  ({currentTabConfig.description}) — Showing {filteredList.length} of {currentList.length}
                </span>
                {selectedRowKeys.size > 0 && (
                  <span style={{ marginLeft: '8px', fontSize: '11px', color: 'var(--accent)', fontWeight: 700 }}>
                    ({selectedRowKeys.size} selected)
                  </span>
                )}
              </div>

              <div style={{ display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap' }}>
                <div style={{ position: 'relative', width: '220px' }}>
                  <Search size={13} style={{ position: 'absolute', left: '8px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                  <input
                    type="text"
                    value={searchQuery}
                    onChange={(e) => { setSearchQuery(e.target.value); setPage(0); }}
                    placeholder={`Search ${currentTabConfig.label.toLowerCase()}...`}
                    style={{ width: '100%', padding: '6px 8px 6px 26px', fontSize: '12px', border: '1px solid var(--line)', borderRadius: '4px', background: 'var(--bg)', color: 'var(--ink)' }}
                  />
                  {searchQuery && (
                    <button onClick={() => setSearchQuery('')} style={{ position: 'absolute', right: '6px', top: '50%', transform: 'translateY(-50%)', background: 'transparent', border: 'none', cursor: 'pointer' }}>
                      <X size={12} />
                    </button>
                  )}
                </div>

                <select
                  value={pageSize}
                  onChange={(e) => { setPageSize(Number(e.target.value)); setPage(0); }}
                  style={{ padding: '6px 8px', fontSize: '12px', border: '1px solid var(--line)', borderRadius: '4px', background: 'var(--bg)', color: 'var(--ink)' }}
                >
                  <option value={15}>15 / page</option>
                  <option value={25}>25 / page</option>
                  <option value={50}>50 / page</option>
                  <option value={100}>100 / page</option>
                  <option value={0}>Show All</option>
                </select>

                <button
                  onClick={() => handleDownloadTabTemplate(activeTab)}
                  title="Download guided Excel template for this tab with 3 sample rows and Instructions_Guide"
                  style={{
                    padding: '6px 10px',
                    borderRadius: '5px',
                    background: 'var(--bg)',
                    color: 'var(--ink)',
                    border: '1px solid var(--line)',
                    fontSize: '12px',
                    fontWeight: 600,
                    cursor: 'pointer',
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '4px'
                  }}
                >
                  <FileSpreadsheet size={13} color="var(--accent)" /> Tab Template
                </button>

                <button
                  onClick={() => (activeTab === 'program' ? handleOpenAddProgram() : setIsAddFormOpen(!isAddFormOpen))}
                  style={{
                    padding: '6px 12px',
                    borderRadius: '5px',
                    background: 'var(--accent)',
                    color: '#fff',
                    border: 'none',
                    fontSize: '12px',
                    fontWeight: 600,
                    cursor: 'pointer',
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '4px'
                  }}
                >
                  <Plus size={13} /> {isAddFormOpen ? 'Close Form' : 'Add Entry'}
                </button>
              </div>
            </div>

            {/* Quick Filter Chips */}
            {(activeTab === 'program' || activeTab === 'college' || activeTab === 'caste') && (
              <div style={{ padding: '8px 16px', background: 'var(--bg)', borderBottom: '1px solid var(--line)', display: 'flex', gap: '6px', alignItems: 'center' }}>
                <span style={{ fontSize: '11px', color: 'var(--muted)', fontWeight: 600 }}>Filters:</span>
                {activeTab === 'program' && [
                  { id: 'all', label: 'All Programmes' },
                  { id: 'fyimp', label: 'Integrated Masters (FYIMP)' },
                  { id: 'regular', label: 'Regular PG / Other' }
                ].map(chip => (
                  <button
                    key={chip.id}
                    onClick={() => { setFilterChip(chip.id); setPage(0); }}
                    style={{
                      padding: '3px 8px',
                      borderRadius: '12px',
                      fontSize: '11px',
                      fontWeight: 500,
                      border: '1px solid var(--line)',
                      background: filterChip === chip.id ? 'var(--accent)' : 'var(--panel)',
                      color: filterChip === chip.id ? '#fff' : 'var(--ink)',
                      cursor: 'pointer'
                    }}
                  >
                    {chip.label}
                  </button>
                ))}
                {activeTab === 'program' && admissionYearsList.length > 0 && (
                  <select
                    value={progYearFilter}
                    onChange={(e) => { setProgYearFilter(e.target.value); setPage(0); }}
                    style={{ marginLeft: 'auto', padding: '3px 8px', borderRadius: '12px', fontSize: '11px', fontWeight: 600, border: '1px solid var(--line)', background: 'var(--panel)', color: 'var(--ink)' }}
                  >
                    <option value="all">All Admission Years</option>
                    {admissionYearsList.map(y => (
                      <option key={y} value={y}>Admission {y}</option>
                    ))}
                  </select>
                )}
                {activeTab === 'college' && [
                  { id: 'all', label: 'All Colleges' },
                  { id: 'dept', label: 'University Departments' },
                  { id: 'campus', label: 'Campuses & Centers' }
                ].map(chip => (
                  <button
                    key={chip.id}
                    onClick={() => { setFilterChip(chip.id); setPage(0); }}
                    style={{
                      padding: '3px 8px',
                      borderRadius: '12px',
                      fontSize: '11px',
                      fontWeight: 500,
                      border: '1px solid var(--line)',
                      background: filterChip === chip.id ? 'var(--accent)' : 'var(--panel)',
                      color: filterChip === chip.id ? '#fff' : 'var(--ink)',
                      cursor: 'pointer'
                    }}
                  >
                    {chip.label}
                  </button>
                ))}
                {activeTab === 'program' && admissionYearsList.length > 0 && (
                  <select
                    value={progYearFilter}
                    onChange={(e) => { setProgYearFilter(e.target.value); setPage(0); }}
                    style={{ marginLeft: 'auto', padding: '3px 8px', borderRadius: '12px', fontSize: '11px', fontWeight: 600, border: '1px solid var(--line)', background: 'var(--panel)', color: 'var(--ink)' }}
                  >
                    <option value="all">All Admission Years</option>
                    {admissionYearsList.map(y => (
                      <option key={y} value={y}>Admission {y}</option>
                    ))}
                  </select>
                )}
              </div>
            )}

            {/* Expandable Add Entry Form */}
            {isAddFormOpen && activeTab !== 'program' && (
              <div style={{ padding: '14px 18px', background: 'var(--bg)', borderBottom: '1px solid var(--line)' }}>
                <form onSubmit={handleAdd}>
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '10px', marginBottom: '10px' }}>
                    {activeTab === 'college' ? (
                      <>
                        <div>
                          <label style={{ display: 'block', fontSize: '11px', fontWeight: 600, color: 'var(--muted)', marginBottom: '3px' }}>CollegeId *</label>
                          <input type="text" value={newClgId} onChange={(e) => setNewClgId(e.target.value)} placeholder="e.g. 435" style={{ width: '100%', padding: '6px', fontSize: '12px', fontFamily: 'monospace' }} />
                        </div>
                        <div>
                          <label style={{ display: 'block', fontSize: '11px', fontWeight: 600, color: 'var(--muted)', marginBottom: '3px' }}>CollegeCode</label>
                          <input type="text" value={newClgCode} onChange={(e) => setNewClgCode(e.target.value)} placeholder="e.g. 435" style={{ width: '100%', padding: '6px', fontSize: '12px', fontFamily: 'monospace' }} />
                        </div>
                        <div>
                          <label style={{ display: 'block', fontSize: '11px', fontWeight: 600, color: 'var(--muted)', marginBottom: '3px' }}>College Name *</label>
                          <input type="text" value={newClgName} onChange={(e) => setNewClgName(e.target.value)} placeholder="e.g. Department of Anthropology" style={{ width: '100%', padding: '6px', fontSize: '12px' }} />
                        </div>
                        <div>
                          <label style={{ display: 'block', fontSize: '11px', fontWeight: 600, color: 'var(--muted)', marginBottom: '3px' }}>CLG Name (Campus)</label>
                          <input type="text" value={newClgRef} onChange={(e) => setNewClgRef(e.target.value)} placeholder="e.g. Dr. Janaki Ammal Campus, Palayad" style={{ width: '100%', padding: '6px', fontSize: '12px' }} />
                        </div>
                      </>
                    ) : (
                      <>
                        <div>
                          <label style={{ display: 'block', fontSize: '11px', fontWeight: 600, color: 'var(--muted)', marginBottom: '3px' }}>{currentTabConfig.nameLabel} *</label>
                          <input type="text" value={newName} onChange={(e) => setNewName(e.target.value)} placeholder={`Enter ${currentTabConfig.nameLabel.toLowerCase()}...`} style={{ width: '100%', padding: '6px', fontSize: '12px' }} />
                        </div>
                        <div>
                          <label style={{ display: 'block', fontSize: '11px', fontWeight: 600, color: 'var(--muted)', marginBottom: '3px' }}>{currentTabConfig.idLabel} *</label>
                          <input type="text" value={newId} onChange={(e) => setNewId(e.target.value)} placeholder={`Enter ${currentTabConfig.idLabel.toLowerCase()}...`} style={{ width: '100%', padding: '6px', fontSize: '12px', fontFamily: 'monospace' }} />
                        </div>
                      </>
                    )}
                  </div>
                  <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '8px' }}>
                    <button type="button" onClick={() => setIsAddFormOpen(false)} style={{ padding: '6px 12px', fontSize: '12px', background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)', borderRadius: '4px' }}>Cancel</button>
                    <button type="submit" style={{ padding: '6px 14px', fontSize: '12px', background: 'var(--accent)', color: '#fff', border: 'none', borderRadius: '4px', fontWeight: 600 }}>Save to {currentTabConfig.label}</button>
                  </div>
                </form>
              </div>
            )}

            {/* Bulk Selection Bar */}
            {selectedRowKeys.size > 0 && (
              <div style={{ padding: '8px 16px', background: 'var(--accent-soft)', borderBottom: '1px solid var(--line)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '12px' }}>
                <span style={{ fontWeight: 600, color: 'var(--accent)' }}>{selectedRowKeys.size} item(s) selected</span>
                <div style={{ display: 'flex', gap: '6px' }}>
                  <button onClick={handleBulkDelete} style={{ padding: '4px 10px', fontSize: '11.5px', background: '#dc2626', color: '#fff', border: 'none', borderRadius: '4px' }}>Delete Selected</button>
                  <button onClick={() => setSelectedRowKeys(new Set())} style={{ padding: '4px 8px', fontSize: '11.5px', background: 'var(--panel)', border: '1px solid var(--line)', borderRadius: '4px' }}>Clear</button>
                </div>
              </div>
            )}

            {/* Table */}
            <div style={{ overflowX: 'auto', minHeight: '380px' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px', textAlign: 'left' }}>
                <thead>
                  <tr style={{ background: 'var(--bg)', borderBottom: '1px solid var(--line)', color: 'var(--muted)', fontSize: '11px', textTransform: 'uppercase' }}>
                    <th style={{ padding: '8px 10px', width: '30px', textAlign: 'center' }}>
                      <input
                        type="checkbox"
                        checked={paginatedList.length > 0 && paginatedList.every((item, idx) => selectedRowKeys.has(`${activeTab}_${(pageSize === 0 ? 0 : page * pageSize) + idx}_${item.id || item.code || item.name}`))}
                        onChange={(e) => {
                          const next = new Set(selectedRowKeys);
                          paginatedList.forEach((item, idx) => {
                            const key = `${activeTab}_${(pageSize === 0 ? 0 : page * pageSize) + idx}_${item.id || item.code || item.name}`;
                            if (e.target.checked) next.add(key);
                            else next.delete(key);
                          });
                          setSelectedRowKeys(next);
                        }}
                      />
                    </th>
                    <th style={{ padding: '8px 10px', width: '30px', textAlign: 'center' }}>#</th>

                    {activeTab === 'program' ? (
                      <>
                        <th onClick={() => handleSort('pgmName')} style={{ padding: '8px 10px', cursor: 'pointer' }}>
                          Admission Portal Name {sortConfig.column === 'pgmName' ? (sortConfig.direction === 'asc' ? '↑' : '↓') : '↕'}
                        </th>
                        <th onClick={() => handleSort('admissionYear')} style={{ padding: '8px 10px', width: '95px', cursor: 'pointer' }}>
                          Adm. Year {sortConfig.column === 'admissionYear' ? (sortConfig.direction === 'asc' ? '↑' : '↓') : '↕'}
                        </th>
                        <th onClick={() => handleSort('code')} style={{ padding: '8px 10px', width: '130px', cursor: 'pointer' }}>
                          ProgramCode {sortConfig.column === 'code' ? (sortConfig.direction === 'asc' ? '↑' : '↓') : '↕'}
                        </th>
                        <th onClick={() => handleSort('workflowId')} style={{ padding: '8px 10px', width: '110px', cursor: 'pointer' }}>
                          workFlowId {sortConfig.column === 'workflowId' ? (sortConfig.direction === 'asc' ? '↑' : '↓') : '↕'}
                        </th>
                        <th onClick={() => handleSort('name')} style={{ padding: '8px 10px', cursor: 'pointer' }}>
                          Our Portal Name &amp; Programme Terms (1–10) {sortConfig.column === 'name' ? (sortConfig.direction === 'asc' ? '↑' : '↓') : '↕'}
                        </th>
                      </>
                    ) : activeTab === 'college' ? (
                      <>
                        <th onClick={() => handleSort('id')} style={{ padding: '8px 10px', width: '110px', cursor: 'pointer' }}>
                          CollegeId {sortConfig.column === 'id' ? (sortConfig.direction === 'asc' ? '↑' : '↓') : '↕'}
                        </th>
                        <th onClick={() => handleSort('code')} style={{ padding: '8px 10px', width: '110px', cursor: 'pointer' }}>
                          CollegeCode {sortConfig.column === 'code' ? (sortConfig.direction === 'asc' ? '↑' : '↓') : '↕'}
                        </th>
                        <th onClick={() => handleSort('name')} style={{ padding: '8px 10px', cursor: 'pointer' }}>
                          College Name {sortConfig.column === 'name' ? (sortConfig.direction === 'asc' ? '↑' : '↓') : '↕'}
                        </th>
                        <th onClick={() => handleSort('clgRef')} style={{ padding: '8px 10px', cursor: 'pointer' }}>
                          CLG Name (Campus) {sortConfig.column === 'clgRef' ? (sortConfig.direction === 'asc' ? '↑' : '↓') : '↕'}
                        </th>
                      </>
                    ) : (
                      <>
                        <th onClick={() => handleSort('name')} style={{ padding: '8px 10px', cursor: 'pointer' }}>
                          {currentTabConfig.nameHeader} {sortConfig.column === 'name' ? (sortConfig.direction === 'asc' ? '↑' : '↓') : '↕'}
                        </th>
                        <th onClick={() => handleSort('id')} style={{ padding: '8px 10px', width: '160px', cursor: 'pointer' }}>
                          {currentTabConfig.idHeader} {sortConfig.column === 'id' ? (sortConfig.direction === 'asc' ? '↑' : '↓') : '↕'}
                        </th>
                      </>
                    )}

                    <th style={{ padding: '8px 10px', width: '70px', textAlign: 'right' }}>Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {paginatedList.map((item, idx) => {
                    const rowNumber = (pageSize === 0 ? 0 : page * pageSize) + idx + 1;
                    const isEditing = editingIdx === currentList.indexOf(item);
                    const rowKey = `${activeTab}_${rowNumber - 1}_${item.id || item.code || item.name}`;
                    const isSelected = selectedRowKeys.has(rowKey);

                    return (
                      <tr key={idx} style={{ borderBottom: '1px solid var(--line)', background: isEditing ? 'rgba(217, 119, 6, 0.08)' : isSelected ? 'var(--accent-soft)' : 'transparent' }}>
                        <td style={{ padding: '8px 10px', textAlign: 'center' }}>
                          <input
                            type="checkbox"
                            checked={isSelected}
                            onChange={(e) => {
                              const next = new Set(selectedRowKeys);
                              if (e.target.checked) next.add(rowKey);
                              else next.delete(rowKey);
                              setSelectedRowKeys(next);
                            }}
                          />
                        </td>
                        <td style={{ padding: '8px 10px', textAlign: 'center', color: 'var(--muted)', fontFamily: 'monospace', fontSize: '11px' }}>
                          {rowNumber}
                        </td>

                        {activeTab === 'program' ? (
                          <>
                            <td style={{ padding: '8px 10px', fontWeight: 600 }}>
                              {item.pgmName}
                            </td>
                            <td style={{ padding: '8px 10px', fontFamily: 'monospace' }}>
                              <span style={{
                                padding: '2px 6px',
                                borderRadius: '4px',
                                background: 'rgba(217, 119, 6, 0.12)',
                                color: 'var(--warning-ink)',
                                border: '1px solid rgba(217, 119, 6, 0.3)',
                                fontSize: '11px',
                                fontWeight: 700
                              }}>
                                {normalizeProgramEntry(item).admissionYear || '-'}
                              </span>
                            </td>
                            <td style={{ padding: '8px 10px' }}>
                              <button onClick={() => handleCopy(item.code, `tab_c_${idx}`)} style={{ padding: '2px 6px', borderRadius: '4px', background: 'rgba(5, 150, 105, 0.1)', color: '#059669', border: '1px solid rgba(5, 150, 105, 0.25)', fontFamily: 'monospace', fontSize: '11px', fontWeight: 700, cursor: 'pointer' }}>
                                {copiedKey === `tab_c_${idx}` ? 'Copied!' : item.code}
                              </button>
                            </td>
                            <td style={{ padding: '8px 10px' }}>
                              <button onClick={() => handleCopy(item.workflowId, `tab_w_${idx}`)} style={{ padding: '2px 6px', borderRadius: '4px', background: 'var(--bg)', color: 'var(--ink)', border: '1px solid var(--line)', fontFamily: 'monospace', fontSize: '11px', fontWeight: 700, cursor: 'pointer' }}>
                                {copiedKey === `tab_w_${idx}` ? 'Copied!' : item.workflowId}
                              </button>
                            </td>
                            <td style={{ padding: '8px 10px', fontSize: '11.5px', color: 'var(--muted)' }}>
                              {renderProgramDetailsCell(item, `tab_${rowNumber}_${item.pgmName}`, false)}
                            </td>
                          </>
                        ) : activeTab === 'college' ? (
                          <>
                            <td style={{ padding: '8px 10px' }}>
                              {isEditing ? <input type="text" value={editClgId} onChange={(e) => setEditClgId(e.target.value)} style={{ width: '100%', fontFamily: 'monospace' }} /> : (
                                <button onClick={() => handleCopy(item.id, `tab_ci_${idx}`)} style={{ padding: '2px 6px', borderRadius: '4px', background: 'rgba(79, 70, 229, 0.1)', color: '#4f46e5', border: '1px solid rgba(79, 70, 229, 0.25)', fontFamily: 'monospace', fontSize: '11px', fontWeight: 700, cursor: 'pointer' }}>
                                  {copiedKey === `tab_ci_${idx}` ? 'Copied!' : item.id}
                                </button>
                              )}
                            </td>
                            <td style={{ padding: '8px 10px', fontFamily: 'monospace', color: 'var(--muted)' }}>
                              {isEditing ? <input type="text" value={editClgCode} onChange={(e) => setEditClgCode(e.target.value)} style={{ width: '100%', fontFamily: 'monospace' }} /> : item.code}
                            </td>
                            <td style={{ padding: '8px 10px', fontWeight: 600 }}>
                              {isEditing ? <input type="text" value={editClgName} onChange={(e) => setEditClgName(e.target.value)} style={{ width: '100%' }} /> : item.name}
                            </td>
                            <td style={{ padding: '8px 10px', fontSize: '11.5px', color: 'var(--muted)' }}>
                              {isEditing ? <input type="text" value={editClgRef} onChange={(e) => setEditClgRef(e.target.value)} style={{ width: '100%' }} /> : item.clgRef}
                            </td>
                          </>
                        ) : (
                          <>
                            <td style={{ padding: '8px 10px', fontWeight: 600 }}>
                              {isEditing ? <input type="text" value={editName} onChange={(e) => setEditName(e.target.value)} style={{ width: '100%' }} /> : item.name}
                            </td>
                            <td style={{ padding: '8px 10px' }}>
                              {isEditing ? <input type="text" value={editId} onChange={(e) => setEditId(e.target.value)} style={{ width: '100%', fontFamily: 'monospace' }} /> : (
                                <button onClick={() => handleCopy(item.id, `tab_id_${idx}`)} style={{ padding: '2px 6px', borderRadius: '4px', background: 'var(--bg)', color: 'var(--ink)', border: '1px solid var(--line)', fontFamily: 'monospace', fontSize: '11px', fontWeight: 700, cursor: 'pointer' }}>
                                  {copiedKey === `tab_id_${idx}` ? 'Copied!' : item.id}
                                </button>
                              )}
                            </td>
                          </>
                        )}

                        <td style={{ padding: '8px 10px', textAlign: 'right' }}>
                          <div style={{ display: 'flex', gap: '4px', justifyContent: 'flex-end' }}>
                            {isEditing ? (
                              <>
                                <button onClick={() => handleSaveEdit(activeTab)} style={{ padding: '4px', background: 'var(--accent)', color: '#fff', border: 'none', borderRadius: '4px', cursor: 'pointer' }}><Check size={12} /></button>
                                <button onClick={() => setEditingIdx(null)} style={{ padding: '4px', background: 'var(--bg)', color: 'var(--muted)', border: '1px solid var(--line)', borderRadius: '4px', cursor: 'pointer' }}><X size={12} /></button>
                              </>
                            ) : (
                              <>
                                {activeTab === 'program' && (
                                  <button
                                    onClick={() => handleOpenCloneYearProgram(item)}
                                    title="Add another Admission Year for this programme"
                                    style={{
                                      padding: '2px 5px',
                                      fontSize: '10px',
                                      fontWeight: 700,
                                      background: 'rgba(217, 119, 6, 0.1)',
                                      color: 'var(--warning-ink)',
                                      border: '1px solid rgba(217, 119, 6, 0.3)',
                                      borderRadius: '4px',
                                      cursor: 'pointer'
                                    }}
                                  >
                                    +Yr
                                  </button>
                                )}
                                <button onClick={() => handleStartEdit(item, activeTab)} style={{ padding: '4px', background: 'transparent', border: 'none', color: 'var(--muted)', cursor: 'pointer' }}><Edit2 size={12} /></button>
                                <button onClick={() => handleDelete(item, activeTab)} style={{ padding: '4px', background: 'transparent', border: 'none', color: '#dc2626', cursor: 'pointer' }}><Trash2 size={12} /></button>
                              </>
                            )}
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            {/* Pagination */}
            {pageSize > 0 && totalPages > 1 && (
              <div style={{ padding: '10px 16px', borderTop: '1px solid var(--line)', background: 'var(--bg)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '12px', color: 'var(--muted)' }}>
                <span>Page {page + 1} of {totalPages} ({filteredList.length} total entries)</span>
                <div style={{ display: 'flex', gap: '4px' }}>
                  <button onClick={() => setPage(p => Math.max(0, p - 1))} disabled={page === 0} style={{ padding: '4px 10px', fontSize: '11.5px', borderRadius: '4px', background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)' }}>Prev</button>
                  <button onClick={() => setPage(p => Math.min(totalPages - 1, p + 1))} disabled={page >= totalPages - 1} style={{ padding: '4px 10px', fontSize: '11.5px', borderRadius: '4px', background: 'var(--panel)', color: 'var(--ink)', border: '1px solid var(--line)' }}>Next</button>
                </div>
              </div>
            )}
          </div>
        )}
      </main>

      {/* Reset Confirmation Modal */}
      {showResetConfirmModal && (
        <div style={{
          position: 'fixed',
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background: 'rgba(0, 0, 0, 0.65)',
          backdropFilter: 'blur(4px)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          zIndex: 1000,
          padding: '20px'
        }}>
          <div style={{
            background: 'var(--panel)',
            border: '1px solid var(--line)',
            borderRadius: '12px',
            maxWidth: '440px',
            width: '100%',
            padding: '24px',
            boxShadow: '0 20px 50px rgba(0, 0, 0, 0.3)',
            display: 'flex',
            flexDirection: 'column',
            gap: '14px'
          }}>
            <div style={{ display: 'flex', gap: '12px', alignItems: 'center' }}>
              <div style={{ padding: '8px', borderRadius: '8px', background: 'rgba(217, 119, 6, 0.12)', color: '#d97706', display: 'flex' }}>
                <ShieldAlert size={22} />
              </div>
              <div>
                <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 700 }}>Reset Master Definitions?</h3>
                <p style={{ margin: '2px 0 0 0', fontSize: '12px', color: 'var(--muted)' }}>Restore official university reference defaults</p>
              </div>
            </div>

            <p style={{ margin: 0, fontSize: '12.5px', color: 'var(--muted)', lineHeight: '1.5' }}>
              This will reset all 9 master registries (Programmes, Colleges, Castes, Categories, Religions, States, Countries, Boards, and Streams) back to official Kannur University default masters. Any custom unexported records will be overwritten.
            </p>

            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '8px', borderTop: '1px solid var(--line)', paddingTop: '12px' }}>
              <button
                onClick={() => setShowResetConfirmModal(false)}
                style={{ padding: '8px 14px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--panel)', color: 'var(--ink)', fontSize: '12.5px', fontWeight: 600, cursor: 'pointer' }}
              >
                Cancel
              </button>
              <button
                onClick={handleConfirmReset}
                style={{ padding: '8px 16px', borderRadius: '6px', border: 'none', background: '#d97706', color: '#fff', fontSize: '12.5px', fontWeight: 600, cursor: 'pointer' }}
              >
                Yes, Reset to University Defaults
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Guide Documentation Modal */}
      {showGuideModal && (
        <div style={{
          position: 'fixed',
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background: 'rgba(0, 0, 0, 0.65)',
          backdropFilter: 'blur(4px)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          zIndex: 1000,
          padding: '20px'
        }}>
          <div style={{
            background: 'var(--panel)',
            border: '1px solid var(--line)',
            borderRadius: '12px',
            maxWidth: '680px',
            width: '100%',
            maxHeight: '90vh',
            display: 'flex',
            flexDirection: 'column',
            overflow: 'hidden',
            boxShadow: '0 20px 50px rgba(0, 0, 0, 0.3)'
          }}>
            <div style={{
              padding: '16px 20px',
              borderBottom: '1px solid var(--line)',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              background: 'var(--bg)'
            }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                <span style={{ color: 'var(--accent)', display: 'flex' }}><HelpCircle size={18} /></span>
                <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 700 }}>Programme &amp; College Master Definitions Guide</h3>
              </div>
              <button
                onClick={() => setShowGuideModal(false)}
                style={{ background: 'transparent', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '2px' }}
              >
                <X size={16} />
              </button>
            </div>

            <div style={{ padding: '20px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '16px', fontSize: '12.5px', lineHeight: '1.6', color: 'var(--ink)' }}>
              <div>
                <strong style={{ fontSize: '13px', display: 'block', marginBottom: '4px' }}>1. What does this tool do?</strong>
                <p style={{ margin: 0, color: 'var(--muted)' }}>
                  This tool manages the master lookup definitions that power Kannur University admission and examination workflows. It resolves fuzzy and non-standard strings into official university IDs for:
                </p>
                <ul style={{ margin: '6px 0 0 0', paddingLeft: '20px', color: 'var(--muted)' }}>
                  <li><strong>Programmes</strong>: Reference Name ↔ ProgramCode ↔ workFlowId ↔ Full Name</li>
                  <li><strong>Colleges</strong>: CollegeId ↔ CollegeCode ↔ College Name ↔ Campus / CLG Name</li>
                  <li><strong>Social &amp; Geographical</strong>: Categories, Castes, Religions, Countries, and States</li>
                  <li><strong>Academic Qualifications</strong>: Qualifying examination and stream specializations</li>
                </ul>
              </div>

              <div>
                <strong style={{ fontSize: '13px', display: 'block', marginBottom: '4px' }}>2. Side-by-Side Dual View &amp; Excel Ingestion</strong>
                <p style={{ margin: 0, color: 'var(--muted)' }}>
                  Switching to <strong>"Side-by-Side View"</strong> displays the Programme Master and College Master registers concurrently on the same screen. You can also upload a single Excel worksheet containing both Programme columns on the left and College columns on the right (separated by an empty column or together). The tool auto-detects both headers simultaneously:
                </p>
                <div style={{ padding: '8px 12px', background: 'var(--bg)', border: '1px solid var(--line)', borderRadius: '6px', fontFamily: 'monospace', fontSize: '11px', marginTop: '6px' }}>
                  Programme Name (Reference) | ProgramCode | workFlowId | Program Name | [empty] | CollegeId | CollegeCode | College Name | CLG Name
                </div>
              </div>

              <div>
                <strong style={{ fontSize: '13px', display: 'block', marginBottom: '4px' }}>3. Interactive String Lookup Resolver &amp; Validator</strong>
                <p style={{ margin: 0, color: 'var(--muted)' }}>
                  Use the live validator at the top to test any raw candidate string (e.g. <code>'Karnataka'</code>, <code>'Kannur IMPES'</code>, <code>'Music Dept'</code>). The simulator highlights exact matches, code matches, or keyword fallbacks instantly before you import student batches.
                </p>
              </div>

              <div>
                <strong style={{ fontSize: '13px', display: 'block', marginBottom: '4px' }}>4. Live Synchronization Across OpsGrid Workbench</strong>
                <p style={{ margin: 0, color: 'var(--muted)' }}>
                  Any updates, additions, or spreadsheet imports saved here are stored in persistent browser storage (<code>localStorage</code>). When you run <strong>Admission Import</strong> or <strong>Admission Report Maker - Row Wise</strong>, they instantly utilize your latest definitions!
                </p>
              </div>

              <div>
                <strong style={{ fontSize: '13px', display: 'block', marginBottom: '4px' }}>5. Kannur University College Email Directory</strong>
                <p style={{ margin: 0, color: 'var(--muted)' }}>
                  Includes verified email contacts for 94 affiliated colleges, examination centers, and university departments. Features include one-click <strong>"Copy All College Emails"</strong> (semicolon-separated for instant pasting into Gmail / Outlook BCC for circulars), Excel export/import, and automatic linking to examination venue codes.
                </p>
              </div>
            </div>

            <div style={{ padding: '12px 20px', borderTop: '1px solid var(--line)', background: 'var(--bg)', display: 'flex', justifyContent: 'flex-end' }}>
              <button
                onClick={() => setShowGuideModal(false)}
                style={{ padding: '7px 16px', borderRadius: '6px', background: 'var(--accent)', color: '#fff', border: 'none', fontSize: '12.5px', fontWeight: 600, cursor: 'pointer' }}
              >
                Got It
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Add / Edit College Email Modal */}
      {showEmailModal && (
        <div style={{
          position: 'fixed',
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background: 'rgba(0, 0, 0, 0.65)',
          backdropFilter: 'blur(4px)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          zIndex: 1000,
          padding: '20px'
        }}>
          <div style={{
            background: 'var(--panel)',
            border: '1px solid var(--line)',
            borderRadius: '12px',
            maxWidth: '520px',
            width: '100%',
            overflow: 'hidden',
            boxShadow: '0 20px 50px rgba(0, 0, 0, 0.3)'
          }}>
            <div style={{
              padding: '14px 18px',
              borderBottom: '1px solid var(--line)',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              background: 'var(--bg)'
            }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                <span style={{ color: '#0284c7', display: 'flex' }}><Mail size={16} /></span>
                <h3 style={{ margin: 0, fontSize: '14.5px', fontWeight: 700 }}>
                  {showEmailModal === 'add' ? 'Add College Email Record' : 'Edit College Email Record'}
                </h3>
              </div>
              <button
                onClick={() => setShowEmailModal(false)}
                style={{ background: 'transparent', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '2px' }}
              >
                <X size={16} />
              </button>
            </div>

            <form onSubmit={handleSaveEmailForm} style={{ padding: '18px', display: 'flex', flexDirection: 'column', gap: '12px' }}>
              <div>
                <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                  College / Venue Code * (e.g. GB, GK, PP, ST)
                </label>
                <input
                  type="text"
                  value={emailForm.code}
                  onChange={(e) => setEmailForm({ ...emailForm, code: e.target.value })}
                  placeholder="e.g. GB"
                  style={{
                    width: '100%',
                    padding: '8px 10px',
                    borderRadius: '6px',
                    border: '1px solid var(--line)',
                    background: 'var(--bg)',
                    color: 'var(--ink)',
                    fontSize: '12.5px',
                    fontFamily: 'monospace',
                    textTransform: 'uppercase',
                    boxSizing: 'border-box'
                  }}
                  required
                />
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                  College / Campus Full Name *
                </label>
                <input
                  type="text"
                  value={emailForm.name}
                  onChange={(e) => setEmailForm({ ...emailForm, name: e.target.value })}
                  placeholder="e.g. Government Brennen College, Thalassery, Kannur"
                  style={{
                    width: '100%',
                    padding: '8px 10px',
                    borderRadius: '6px',
                    border: '1px solid var(--line)',
                    background: 'var(--bg)',
                    color: 'var(--ink)',
                    fontSize: '12.5px',
                    boxSizing: 'border-box'
                  }}
                  required
                />
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                  Official Email Address * (Primary or Principal Email)
                </label>
                <input
                  type="email"
                  value={emailForm.email}
                  onChange={(e) => setEmailForm({ ...emailForm, email: e.target.value })}
                  placeholder="e.g. principal@example.edu"
                  style={{
                    width: '100%',
                    padding: '8px 10px',
                    borderRadius: '6px',
                    border: '1px solid var(--line)',
                    background: 'var(--bg)',
                    color: 'var(--ink)',
                    fontSize: '12.5px',
                    fontFamily: 'monospace',
                    boxSizing: 'border-box'
                  }}
                  required
                />
              </div>

              <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '8px', marginTop: '10px' }}>
                <button
                  type="button"
                  onClick={() => setShowEmailModal(false)}
                  style={{
                    padding: '6px 14px',
                    borderRadius: '6px',
                    background: 'var(--bg)',
                    color: 'var(--ink)',
                    border: '1px solid var(--line)',
                    fontSize: '12px',
                    cursor: 'pointer'
                  }}
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  style={{
                    padding: '6px 16px',
                    borderRadius: '6px',
                    background: '#0284c7',
                    color: '#fff',
                    border: 'none',
                    fontSize: '12px',
                    fontWeight: 600,
                    cursor: 'pointer'
                  }}
                >
                  {showEmailModal === 'add' ? 'Save College Email' : 'Update Record'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ADD / EDIT USER DETAIL MODAL */}
      {showUserModal && (
        <div style={{
          position: 'fixed',
          inset: 0,
          background: 'rgba(0, 0, 0, 0.5)',
          backdropFilter: 'blur(3px)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          zIndex: 100,
          padding: '20px'
        }}>
          <div style={{
            background: 'var(--panel)',
            border: '1px solid var(--line)',
            borderRadius: '12px',
            maxWidth: '520px',
            width: '100%',
            padding: '24px',
            boxShadow: '0 20px 50px rgba(0, 0, 0, 0.2)'
          }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                <div style={{ padding: '6px', borderRadius: '6px', background: 'rgba(124, 58, 237, 0.12)', color: '#7c3aed', display: 'flex' }}>
                  <UserCheck size={16} />
                </div>
                <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 800 }}>
                  {showUserModal === 'add' ? 'Add User Detail Record' : 'Edit User Detail Record'}
                </h3>
              </div>
              <button
                onClick={() => setShowUserModal(false)}
                style={{ background: 'transparent', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '4px' }}
              >
                <X size={16} />
              </button>
            </div>

            <form onSubmit={handleSaveUserForm} style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '10px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                    College Code
                  </label>
                  <input
                    type="text"
                    value={userForm.collegeCode}
                    onChange={(e) => setUserForm({ ...userForm, collegeCode: e.target.value })}
                    placeholder="e.g. AL"
                    style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px', boxSizing: 'border-box' }}
                  />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                    College District
                  </label>
                  <input
                    type="text"
                    value={userForm.collegeDistrict}
                    onChange={(e) => setUserForm({ ...userForm, collegeDistrict: e.target.value })}
                    placeholder="Kannur / Kasaragod / Wayanad"
                    style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px', boxSizing: 'border-box' }}
                  />
                </div>
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                  College Name
                </label>
                <input
                  type="text"
                  value={userForm.collegeName}
                  onChange={(e) => setUserForm({ ...userForm, collegeName: e.target.value })}
                  placeholder="e.g. Al-Maquar Arabic College, Nadukani"
                  style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px', boxSizing: 'border-box' }}
                />
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '10px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                    Name *
                  </label>
                  <input
                    type="text"
                    value={userForm.name}
                    onChange={(e) => setUserForm({ ...userForm, name: e.target.value })}
                    placeholder="e.g. Sample Faculty"
                    required
                    style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px', boxSizing: 'border-box' }}
                  />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                    Mobile
                  </label>
                  <input
                    type="text"
                    value={userForm.mobile}
                    onChange={(e) => setUserForm({ ...userForm, mobile: e.target.value })}
                    placeholder="e.g. 9000000000"
                    style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px', fontFamily: 'monospace', boxSizing: 'border-box' }}
                  />
                </div>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '10px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                    Email
                  </label>
                  <input
                    type="email"
                    value={userForm.email}
                    onChange={(e) => setUserForm({ ...userForm, email: e.target.value })}
                    placeholder="e.g. user@example.com"
                    style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px', fontFamily: 'monospace', boxSizing: 'border-box' }}
                  />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                    Faculty Index
                  </label>
                  <input
                    type="text"
                    value={userForm.facultyIndex}
                    onChange={(e) => setUserForm({ ...userForm, facultyIndex: e.target.value })}
                    placeholder="e.g. 99ara0001"
                    style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px', fontFamily: 'monospace', boxSizing: 'border-box' }}
                  />
                </div>
              </div>

              <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '8px', marginTop: '10px' }}>
                <button
                  type="button"
                  onClick={() => setShowUserModal(false)}
                  style={{ padding: '6px 14px', borderRadius: '6px', background: 'var(--bg)', color: 'var(--ink)', border: '1px solid var(--line)', fontSize: '12px', cursor: 'pointer' }}
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  style={{ padding: '6px 16px', borderRadius: '6px', background: '#7c3aed', color: '#fff', border: 'none', fontSize: '12px', fontWeight: 600, cursor: 'pointer' }}
                >
                  {showUserModal === 'add' ? 'Save User Detail' : 'Update Record'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Programme & Multi-Term (1 to 10) Add/Edit Modal */}
      {progModalState && (
        <div style={{
          position: 'fixed',
          inset: 0,
          background: 'rgba(0,0,0,0.45)',
          zIndex: 1000,
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          padding: '16px'
        }}>
          <div style={{
            background: 'var(--panel)',
            border: '1px solid var(--line)',
            borderRadius: '10px',
            width: '100%',
            maxWidth: '820px',
            maxHeight: '90vh',
            overflowY: 'auto',
            padding: '20px',
            boxShadow: '0 20px 50px rgba(0,0,0,0.2)'
          }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '14px' }}>
              <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 700, display: 'flex', alignItems: 'center', gap: '8px' }}>
                <BookOpen size={17} color="#059669" />
                {progModalState.mode === 'add' ? 'Add Programme & Terms' : 'Edit Programme & Terms'}
              </h3>
              <button type="button" onClick={() => setProgModalState(null)} style={{ background: 'transparent', border: 'none', color: 'var(--muted)', cursor: 'pointer' }}>
                <X size={18} />
              </button>
            </div>

            <form onSubmit={handleSaveProgramModal} style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
              <div>
                <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                  Programme Name (Kannur University Admission Portal) *
                </label>
                <input
                  type="text"
                  value={progForm.pgmName}
                  onChange={(e) => setProgForm({ ...progForm, pgmName: e.target.value })}
                  placeholder="e.g. FYUGP BA Kannada"
                  required
                  style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px', boxSizing: 'border-box' }}
                />
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: '10px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                    Admission Year *
                  </label>
                  <input
                    type="text"
                    value={progForm.admissionYear}
                    onChange={(e) => setProgForm({ ...progForm, admissionYear: e.target.value })}
                    placeholder="e.g. 2024, 2025"
                    required
                    style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px', fontFamily: 'monospace', boxSizing: 'border-box' }}
                  />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                    ProgramCode *
                  </label>
                  <input
                    type="text"
                    value={progForm.code}
                    onChange={(e) => setProgForm({ ...progForm, code: e.target.value })}
                    placeholder="e.g. UCAKANGS25"
                    required
                    style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px', fontFamily: 'monospace', boxSizing: 'border-box' }}
                  />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                    workFlowId *
                  </label>
                  <input
                    type="text"
                    value={progForm.workflowId}
                    onChange={(e) => setProgForm({ ...progForm, workflowId: e.target.value })}
                    placeholder="e.g. 82"
                    required
                    style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px', fontFamily: 'monospace', boxSizing: 'border-box' }}
                  />
                </div>
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '11.5px', fontWeight: 600, color: 'var(--muted)', marginBottom: '4px' }}>
                  Programme Name in Our Portal * <span style={{ fontWeight: 400, fontSize: '10.5px' }}>(can vary per Admission Year)</span>
                </label>
                <input
                  type="text"
                  value={progForm.portalProgramName}
                  onChange={(e) => setProgForm({ ...progForm, portalProgramName: e.target.value })}
                  placeholder="e.g. Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada"
                  required
                  style={{ width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12.5px', boxSizing: 'border-box' }}
                />
              </div>

              <div style={{ border: '1px solid var(--line)', borderRadius: '8px', padding: '12px', background: 'var(--bg)' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '10px' }}>
                  <div>
                    <span style={{ fontSize: '12px', fontWeight: 700, color: 'var(--ink)' }}>
                      Programme Terms * ({progForm.termDetails.length} / {MAX_PROGRAM_TERMS})
                    </span>
                    <div style={{ fontSize: '10.5px', color: 'var(--muted)' }}>
                      Each term stores Programme Year (e.g. Year I), Programme Term (e.g. SEMESTER I), and full Programme Term Name (1 to {MAX_PROGRAM_TERMS}).
                    </div>
                  </div>
                  <button
                    type="button"
                    disabled={progForm.termDetails.length >= MAX_PROGRAM_TERMS}
                    onClick={() => {
                      if (progForm.termDetails.length >= MAX_PROGRAM_TERMS) return;
                      const suggested = suggestNextProgramTerm(progForm.portalProgramName, progForm.termDetails);
                      setProgForm({ ...progForm, termDetails: [...progForm.termDetails, suggested] });
                    }}
                    style={{
                      padding: '4px 10px',
                      borderRadius: '5px',
                      background: progForm.termDetails.length >= MAX_PROGRAM_TERMS ? 'var(--line)' : '#059669',
                      color: progForm.termDetails.length >= MAX_PROGRAM_TERMS ? 'var(--muted)' : '#fff',
                      border: 'none',
                      fontSize: '11.5px',
                      fontWeight: 600,
                      cursor: progForm.termDetails.length >= MAX_PROGRAM_TERMS ? 'not-allowed' : 'pointer',
                      display: 'inline-flex',
                      alignItems: 'center',
                      gap: '4px'
                    }}
                  >
                    <Plus size={12} /> Add Term ({progForm.termDetails.length}/{MAX_PROGRAM_TERMS})
                  </button>
                </div>

                <div style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
                  {progForm.termDetails.map((td, tIdx) => (
                    <div key={tIdx} style={{
                      padding: '8px 10px',
                      borderRadius: '6px',
                      border: '1px solid var(--line)',
                      background: 'var(--panel)',
                      display: 'flex',
                      flexDirection: 'column',
                      gap: '6px'
                    }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                        <span style={{
                          minWidth: '48px',
                          fontSize: '11px',
                          fontWeight: 700,
                          fontFamily: 'monospace',
                          color: '#059669',
                          background: 'rgba(5, 150, 105, 0.1)',
                          padding: '4px 6px',
                          borderRadius: '4px',
                          textAlign: 'center'
                        }}>
                          #{tIdx + 1}
                        </span>
                        <div style={{ flex: '1 1 130px' }}>
                          <label style={{ display: 'block', fontSize: '10px', fontWeight: 700, color: 'var(--muted)', marginBottom: '2px' }}>
                            Programme Year
                          </label>
                          <input
                            type="text"
                            value={td.year}
                            onChange={(e) => {
                              const next = [...progForm.termDetails];
                              next[tIdx] = { ...next[tIdx], year: e.target.value };
                              setProgForm({ ...progForm, termDetails: next });
                            }}
                            placeholder="e.g. Year I"
                            style={{ width: '100%', padding: '5px 8px', borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '11.5px', boxSizing: 'border-box' }}
                          />
                        </div>
                        <div style={{ flex: '1 1 150px' }}>
                          <label style={{ display: 'block', fontSize: '10px', fontWeight: 700, color: 'var(--muted)', marginBottom: '2px' }}>
                            Programme Term
                          </label>
                          <input
                            type="text"
                            value={td.term}
                            onChange={(e) => {
                              const next = [...progForm.termDetails];
                              next[tIdx] = { ...next[tIdx], term: e.target.value };
                              setProgForm({ ...progForm, termDetails: next });
                            }}
                            placeholder="e.g. SEMESTER I"
                            style={{ width: '100%', padding: '5px 8px', borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '11.5px', boxSizing: 'border-box' }}
                          />
                        </div>
                        <button
                          type="button"
                          disabled={progForm.termDetails.length <= 1}
                          onClick={() => {
                            if (progForm.termDetails.length <= 1) return;
                            setProgForm({ ...progForm, termDetails: progForm.termDetails.filter((_, i) => i !== tIdx) });
                          }}
                          title={progForm.termDetails.length <= 1 ? 'At least 1 term is required' : `Remove Term #${tIdx + 1}`}
                          style={{
                            marginTop: '14px',
                            padding: '6px',
                            borderRadius: '5px',
                            border: '1px solid var(--line)',
                            background: 'var(--bg)',
                            color: progForm.termDetails.length <= 1 ? 'var(--line)' : '#dc2626',
                            cursor: progForm.termDetails.length <= 1 ? 'not-allowed' : 'pointer',
                            display: 'flex',
                            alignItems: 'center'
                          }}
                        >
                          <Trash2 size={13} />
                        </button>
                      </div>
                      <div>
                        <label style={{ display: 'block', fontSize: '10px', fontWeight: 700, color: 'var(--muted)', marginBottom: '2px' }}>
                          Programme Term Name *
                        </label>
                        <input
                          type="text"
                          value={td.name}
                          onChange={(e) => {
                            const val = e.target.value;
                            const next = [...progForm.termDetails];
                            const extracted = parseProgramTermMetadata(val);
                            next[tIdx] = {
                              year: next[tIdx].year || extracted.year,
                              term: next[tIdx].term || extracted.term,
                              name: val
                            };
                            setProgForm({ ...progForm, termDetails: next });
                          }}
                          placeholder="e.g. Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology-FYIMP Year I SEMESTER I"
                          required
                          style={{ width: '100%', padding: '6px 9px', borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', fontSize: '12px', boxSizing: 'border-box' }}
                        />
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '8px', marginTop: '6px' }}>
                <button
                  type="button"
                  onClick={() => setProgModalState(null)}
                  style={{ padding: '6px 14px', borderRadius: '6px', background: 'var(--bg)', color: 'var(--ink)', border: '1px solid var(--line)', fontSize: '12px', cursor: 'pointer' }}
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  style={{ padding: '6px 16px', borderRadius: '6px', background: '#059669', color: '#fff', border: 'none', fontSize: '12px', fontWeight: 600, cursor: 'pointer' }}
                >
                  {progModalState.mode === 'add' ? 'Save Programme' : 'Update Programme & Terms'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}
