import { useState, useMemo, useEffect, Fragment } from 'react';
import { Link, useNavigate, useLocation } from 'react-router-dom';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import {
  ArrowLeft,
  Users,
  GitCompare,
  Download,
  Upload,
  Search,
  X,
  FileSpreadsheet,
  Sliders,
  Calculator,
  Trash2,
  UserX,
  AlertTriangle,
  PauseCircle,
  TrendingUp,
  ChevronDown,
  ChevronRight
} from 'lucide-react';
import {
  parseSheetWithHeaderScan,
  buildSimulationRecordsFromRows,
  computeStudentCourseSimulationData,
  computeStudentSummarySimulationData,
  computeStudentComparisonStats,
  buildStudentSimulationExportWorkbook,
  buildAbsentLookup,
  buildMalpracticeLookup,
  buildHeldbackLookup,
  createAbsentTemplateWorkbook,
  createMalpracticeTemplateWorkbook,
  createHeldbackTemplateWorkbook,
  parseExceptionFiles,
  saveSimulationSessionSnapshot,
  getSimulationSessionSnapshot,
  normalizeKey
} from '../utils/adesSimulationHelpers';

const PAGE_SIZE = 200;

const AdesStudentSimulationPage = () => {
  const navigate = useNavigate();
  const location = useLocation();

  const [isProcessing, setIsProcessing] = useState(false);
  const [statusMsg, setStatusMsg] = useState(null);
  const [uploadedFiles, setUploadedFiles] = useState([]);
  const [workbook, setWorkbook] = useState(null);
  const [sheetNames, setSheetNames] = useState([]);
  const [selectedSheet, setSelectedSheet] = useState('');
  const [sourceDatasets, setSourceDatasets] = useState([]);

  const [absentMap, setAbsentMap] = useState(null);
  const [absentList, setAbsentList] = useState([]);
  const [absentFileNames, setAbsentFileNames] = useState([]);
  const [malpracticeMap, setMalpracticeMap] = useState(null);
  const [malpracticeList, setMalpracticeList] = useState([]);
  const [malpracticeFileNames, setMalpracticeFileNames] = useState([]);
  const [heldbackMap, setHeldbackMap] = useState(null);
  const [heldbackList, setHeldbackList] = useState([]);
  const [heldbackFileNames, setHeldbackFileNames] = useState([]);

  const [allowPrOnlyModeration, setAllowPrOnlyModeration] = useState(false);
  const [isDragging, setIsDragging] = useState(false);

  const [viewMode, setViewMode] = useState('comparison'); // 'comparison' | 'summary'
  const [compareLevelA, setCompareLevelA] = useState(0);
  const [compareLevelB, setCompareLevelB] = useState(5);
  const [searchQuery, setSearchQuery] = useState('');
  const [programFilter, setProgramFilter] = useState('ALL');
  const [courseFilter, setCourseFilter] = useState('ALL');
  const [outcomeFilter, setOutcomeFilter] = useState('ALL'); // ALL | RESCUED_AB | RESCUED_ANY | RAW_PASS | FAIL_AT_B | EXCEPTIONS
  const [expandedStudentKeys, setExpandedStudentKeys] = useState(() => new Set());
  const [currentPage, setCurrentPage] = useState(1);

  const [availableSnapshot, setAvailableSnapshot] = useState(() => getSimulationSessionSnapshot());

  const applySnapshot = (snap) => {
    if (!snap || !snap.sourceDatasets?.length) return;
    setUploadedFiles(snap.uploadedFiles || []);
    setWorkbook(snap.workbook || null);
    setSheetNames(snap.sheetNames || []);
    setSelectedSheet(snap.selectedSheet || '');
    setSourceDatasets(snap.sourceDatasets || []);
    setAbsentMap(snap.absentMap || null);
    setAbsentList(snap.absentList || []);
    setAbsentFileNames(snap.absentFileNames || []);
    setMalpracticeMap(snap.malpracticeMap || null);
    setMalpracticeList(snap.malpracticeList || []);
    setMalpracticeFileNames(snap.malpracticeFileNames || []);
    setHeldbackMap(snap.heldbackMap || null);
    setHeldbackList(snap.heldbackList || []);
    setHeldbackFileNames(snap.heldbackFileNames || []);
    setAllowPrOnlyModeration(Boolean(snap.allowPrOnlyModeration));
    setProgramFilter('ALL');
    setCourseFilter('ALL');
    setOutcomeFilter('ALL');
    setSearchQuery('');
    setCurrentPage(1);
    setStatusMsg({
      text: `Synced ${snap.uploadedFiles?.join(', ') || 'simulation data'} from active Pass Simulation session.`,
      type: 'success'
    });
  };

  useEffect(() => {
    const params = new URLSearchParams(location.search);
    if (params.get('sync') === '1') {
      const snap = getSimulationSessionSnapshot();
      if (snap?.sourceDatasets?.length) {
        applySnapshot(snap);
      }
    }
  }, [location.search]);

  const scoreSheetNameBonus = (sName) => {
    const sNorm = normalizeKey(sName);
    if (sNorm.includes('sourcefile') || sNorm.includes('source') || sNorm.includes('raw')) return 10;
    if (sNorm.includes('result') || sNorm.includes('marks') || sNorm.includes('exam') || sNorm.includes('output')) return 6;
    return 0;
  };

  const extractBestSheetFromWorkbook = (wb) => {
    let bestSheet = wb.SheetNames[0];
    let highestTotalScore = -1;
    let bestParsed = null;

    wb.SheetNames.forEach((sName) => {
      const ws = wb.Sheets[sName];
      const parsed = parseSheetWithHeaderScan(ws);
      const totalScore = parsed.score + scoreSheetNameBonus(sName) + (parsed.rows.length > 0 ? 4 : 0);
      if (totalScore > highestTotalScore) {
        highestTotalScore = totalScore;
        bestSheet = sName;
        bestParsed = parsed;
      }
    });

    return { bestSheet, bestParsed };
  };

  const processFiles = async (fileList) => {
    const files = Array.from(fileList || []);
    if (files.length === 0) return;

    setIsProcessing(true);
    setStatusMsg({ text: `Analyzing ${files.length} file(s)...`, type: 'info' });

    try {
      const nextDatasets = [];
      const fileNames = [];
      let singleWorkbook = null;
      let singleSheetNames = [];
      let singleBestSheet = '';

      for (const file of files) {
        const lowerName = String(file.name || '').toLowerCase();
        if (lowerName.endsWith('.zip')) {
          const buf = await file.arrayBuffer();
          const zip = await JSZip.loadAsync(buf);
          const entries = Object.keys(zip.files).filter(
            (n) => !zip.files[n].dir && !n.includes('__MACOSX') && /\.(xlsx|xls|xlsm|csv)$/i.test(n)
          );
          for (const entryName of entries) {
            const uint8 = await zip.files[entryName].async('uint8array');
            const wb = XLSX.read(uint8, { type: 'array', cellStyles: false, cellNF: false, cellHTML: false, sheetStubs: false });
            if (wb?.SheetNames?.length) {
              const { bestParsed } = extractBestSheetFromWorkbook(wb);
              if (bestParsed && bestParsed.rows.length > 0) {
                nextDatasets.push({ rows: bestParsed.rows, headerMap: bestParsed.headerMap });
              }
            }
          }
          fileNames.push(file.name);
        } else {
          const buf = await file.arrayBuffer();
          const data = new Uint8Array(buf);
          const wb = XLSX.read(data, { type: 'array', cellStyles: false, cellNF: false, cellHTML: false, sheetStubs: false });
          if (wb?.SheetNames?.length) {
            const { bestSheet, bestParsed } = extractBestSheetFromWorkbook(wb);
            if (files.length === 1) {
              singleWorkbook = wb;
              singleSheetNames = wb.SheetNames;
              singleBestSheet = bestSheet;
            }
            if (bestParsed && bestParsed.rows.length > 0) {
              nextDatasets.push({ rows: bestParsed.rows, headerMap: bestParsed.headerMap });
            }
          }
          fileNames.push(file.name);
        }
      }

      if (nextDatasets.length === 0) {
        setStatusMsg({ text: 'No valid ADES course/mark rows found in uploaded file(s).', type: 'warning' });
        setIsProcessing(false);
        return;
      }

      const estimatedCount = nextDatasets.reduce(
        (sum, ds) => sum + buildSimulationRecordsFromRows(ds.rows, ds.headerMap, { absentMap, malpracticeMap, heldbackMap }).length,
        0
      );

      setWorkbook(singleWorkbook);
      setSheetNames(singleSheetNames);
      setSelectedSheet(singleBestSheet);
      setUploadedFiles(fileNames);
      setSourceDatasets(nextDatasets);
      setProgramFilter('ALL');
      setCourseFilter('ALL');
      setOutcomeFilter('ALL');
      setSearchQuery('');
      setCurrentPage(1);
      setStatusMsg({
        text: `Loaded ${estimatedCount.toLocaleString()} student-course records from ${fileNames.join(', ')}.`,
        type: 'success'
      });
    } catch (err) {
      console.error('ADES Student Pass Simulation upload failed:', err);
      setStatusMsg({ text: `Failed to parse file: ${err.message}`, type: 'error' });
    } finally {
      setIsProcessing(false);
    }
  };

  const handleFileUpload = async (e) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    await processFiles(files);
    if (e.target) e.target.value = '';
  };

  const handleDrop = async (e) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    if (e.dataTransfer?.files?.length) {
      await processFiles(e.dataTransfer.files);
    }
  };

  const handleAbsentExcelUpload = async (e) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    try {
      const { map, list, names } = await parseExceptionFiles(files, buildAbsentLookup);
      setAbsentMap(map);
      setAbsentList(list);
      setAbsentFileNames(names);
      setCurrentPage(1);
      setStatusMsg({ text: `Loaded ${list.length} Absent Mark Entry record(s) from ${names.join(', ')}.`, type: 'success' });
    } catch (err) {
      setStatusMsg({ text: `Failed to parse Absent Entry file: ${err.message}`, type: 'error' });
    } finally {
      if (e.target) e.target.value = '';
    }
  };

  const handleMalpracticeExcelUpload = async (e) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    try {
      const { map, list, names } = await parseExceptionFiles(files, buildMalpracticeLookup);
      setMalpracticeMap(map);
      setMalpracticeList(list);
      setMalpracticeFileNames(names);
      setCurrentPage(1);
      setStatusMsg({ text: `Loaded ${list.length} Malpractice Record Entry item(s) from ${names.join(', ')}.`, type: 'success' });
    } catch (err) {
      setStatusMsg({ text: `Failed to parse Malpractice Entry file: ${err.message}`, type: 'error' });
    } finally {
      if (e.target) e.target.value = '';
    }
  };

  const handleHeldbackExcelUpload = async (e) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    try {
      const { map, list, names } = await parseExceptionFiles(files, buildHeldbackLookup);
      setHeldbackMap(map);
      setHeldbackList(list);
      setHeldbackFileNames(names);
      setCurrentPage(1);
      setStatusMsg({ text: `Loaded ${list.length} Heldback Record Entry item(s) from ${names.join(', ')}.`, type: 'success' });
    } catch (err) {
      setStatusMsg({ text: `Failed to parse Heldback Entry file: ${err.message}`, type: 'error' });
    } finally {
      if (e.target) e.target.value = '';
    }
  };

  const handleSheetChange = (sheetName) => {
    if (!workbook) return;
    setSelectedSheet(sheetName);
    const ws = workbook.Sheets[sheetName];
    const parsed = parseSheetWithHeaderScan(ws);
    if (!parsed.rows || parsed.rows.length === 0) {
      setSourceDatasets([]);
      setStatusMsg({ text: `Sheet "${sheetName}" has no valid rows.`, type: 'warning' });
      return;
    }
    const nextCount = buildSimulationRecordsFromRows(parsed.rows, parsed.headerMap, {
      absentMap,
      malpracticeMap,
      heldbackMap
    }).length;
    setSourceDatasets([{ rows: parsed.rows, headerMap: parsed.headerMap }]);
    setProgramFilter('ALL');
    setCourseFilter('ALL');
    setCurrentPage(1);
    setStatusMsg({
      text: `Switched to "${sheetName}": ${nextCount.toLocaleString()} student-course records.`,
      type: 'success'
    });
  };

  const handleReset = () => {
    setUploadedFiles([]);
    setWorkbook(null);
    setSheetNames([]);
    setSelectedSheet('');
    setSourceDatasets([]);
    setProgramFilter('ALL');
    setCourseFilter('ALL');
    setOutcomeFilter('ALL');
    setSearchQuery('');
    setCurrentPage(1);
    setAvailableSnapshot(getSimulationSessionSnapshot());
    setStatusMsg(null);
  };

  const handleOpenCourseWise = () => {
    if (sourceDatasets.length > 0) {
      saveSimulationSessionSnapshot({
        uploadedFiles,
        workbook,
        sheetNames,
        selectedSheet,
        sourceDatasets,
        absentMap,
        absentList,
        absentFileNames,
        malpracticeMap,
        malpracticeList,
        malpracticeFileNames,
        heldbackMap,
        heldbackList,
        heldbackFileNames,
        allowPrOnlyModeration
      });
      navigate('/ades-pass-simulation?sync=1');
    } else {
      navigate('/ades-pass-simulation');
    }
  };

  const records = useMemo(() => {
    if (!sourceDatasets || sourceDatasets.length === 0) return [];
    return sourceDatasets.flatMap((ds) =>
      buildSimulationRecordsFromRows(ds.rows, ds.headerMap, {
        absentMap,
        malpracticeMap,
        heldbackMap
      })
    );
  }, [sourceDatasets, absentMap, malpracticeMap, heldbackMap]);

  const allStudentCourseRows = useMemo(
    () => computeStudentCourseSimulationData(records, allowPrOnlyModeration),
    [records, allowPrOnlyModeration]
  );

  const distinctPrograms = useMemo(() => {
    const set = new Set();
    allStudentCourseRows.forEach((r) => {
      if (r.program) set.add(r.program);
    });
    return Array.from(set).sort();
  }, [allStudentCourseRows]);

  const distinctCourses = useMemo(() => {
    const map = new Map();
    allStudentCourseRows.forEach((r) => {
      if (r.courseCode && !map.has(r.courseCode)) {
        map.set(r.courseCode, r.courseName ? `${r.courseCode} — ${r.courseName}` : r.courseCode);
      }
    });
    return Array.from(map.entries()).sort((a, b) => a[0].localeCompare(b[0]));
  }, [allStudentCourseRows]);

  const filteredStudentCourseRows = useMemo(() => {
    let list = allStudentCourseRows;
    if (programFilter !== 'ALL') {
      list = list.filter((r) => r.program === programFilter);
    }
    if (courseFilter !== 'ALL') {
      list = list.filter((r) => r.courseCode === courseFilter);
    }
    if (searchQuery.trim()) {
      const q = searchQuery.toLowerCase().trim();
      list = list.filter(
        (r) =>
          r.prn.toLowerCase().includes(q) ||
          r.seat.toLowerCase().includes(q) ||
          r.studentName.toLowerCase().includes(q) ||
          r.courseCode.toLowerCase().includes(q) ||
          r.courseName.toLowerCase().includes(q) ||
          r.program.toLowerCase().includes(q)
      );
    }
    if (outcomeFilter === 'RESCUED_AB') {
      list = list.filter((r) => !r.passAtMod[compareLevelA] && r.passAtMod[compareLevelB]);
    } else if (outcomeFilter === 'RESCUED_ANY') {
      list = list.filter((r) => !r.isExcluded && !r.passAtMod[0] && r.passAtMod[10]);
    } else if (outcomeFilter === 'RAW_PASS') {
      list = list.filter((r) => r.passAtMod[0]);
    } else if (outcomeFilter === 'FAIL_AT_B') {
      list = list.filter((r) => !r.isExcluded && !r.passAtMod[compareLevelB]);
    } else if (outcomeFilter === 'EXCEPTIONS') {
      list = list.filter((r) => r.isAbsent || r.isMalpractice || r.isHeldback || r.isHeld);
    }
    return list;
  }, [allStudentCourseRows, programFilter, courseFilter, searchQuery, outcomeFilter, compareLevelA, compareLevelB]);

  const studentSummaries = useMemo(
    () => computeStudentSummarySimulationData(filteredStudentCourseRows, allowPrOnlyModeration),
    [filteredStudentCourseRows, allowPrOnlyModeration]
  );

  const comparisonStats = useMemo(
    () => computeStudentComparisonStats(studentSummaries, filteredStudentCourseRows, compareLevelA, compareLevelB),
    [studentSummaries, filteredStudentCourseRows, compareLevelA, compareLevelB]
  );

  const activeList = viewMode === 'comparison' ? filteredStudentCourseRows : studentSummaries;
  const totalPages = Math.max(1, Math.ceil(activeList.length / PAGE_SIZE));
  const safePage = Math.min(currentPage, totalPages);
  const pagedList = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return activeList.slice(start, start + PAGE_SIZE);
  }, [activeList, safePage]);

  const toggleExpandStudent = (key) => {
    setExpandedStudentKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  const handleExportExcel = () => {
    if (!filteredStudentCourseRows.length && !allStudentCourseRows.length) {
      setStatusMsg({ text: 'No student simulation data available to export.', type: 'error' });
      return;
    }
    const wb = buildStudentSimulationExportWorkbook(studentSummaries, filteredStudentCourseRows, compareLevelA, compareLevelB);
    XLSX.writeFile(wb, 'student_wise_pass_simulation.xlsx');
    setStatusMsg({
      text: `Downloaded student_wise_pass_simulation.xlsx (${studentSummaries.length} students, ${filteredStudentCourseRows.length} paper rows).`,
      type: 'success'
    });
  };

  return (
    <div style={{ padding: '28px 32px', maxWidth: '1540px', margin: '0 auto', minHeight: '100vh' }}>
      {/* Header */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px', marginBottom: '20px' }}>
        <div>
          <Link
            to="/"
            style={{
              textDecoration: 'none',
              color: 'var(--accent)',
              fontWeight: 600,
              fontSize: '13px',
              display: 'inline-flex',
              alignItems: 'center',
              gap: '6px',
              marginBottom: '8px'
            }}
          >
            <ArrowLeft size={14} /> Back to Portal
          </Link>
          <h2 style={{ margin: 0, display: 'flex', alignItems: 'center', gap: '10px', fontSize: '22px' }}>
            <Users size={24} color="#0ea5e9" />
            <span>ADES Student-Wise Pass Simulation (+0 to +10 Comparison)</span>
          </h2>
          <p style={{ margin: '4px 0 0', color: 'var(--muted)', fontSize: '13.5px' }}>
            Inspect individual student marks, deficits, exceptions (Absent / Malpractice / Heldback), and compare outcomes side-by-side across moderation levels +0 to +10.
          </p>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
          <button
            type="button"
            onClick={handleOpenCourseWise}
            style={{
              padding: '7px 12px',
              borderRadius: '6px',
              border: '1px solid #10b981',
              background: 'rgba(16, 185, 129, 0.08)',
              color: '#059669',
              fontSize: '12.5px',
              fontWeight: 700,
              display: 'inline-flex',
              alignItems: 'center',
              gap: '6px',
              cursor: 'pointer'
            }}
          >
            <TrendingUp size={14} /> Course-Wise Simulation
          </button>
          <Link
            to="/ades-result-calculator"
            style={{
              textDecoration: 'none',
              padding: '7px 12px',
              borderRadius: '6px',
              border: '1px solid var(--line)',
              background: 'var(--panel)',
              color: 'var(--ink)',
              fontSize: '12.5px',
              fontWeight: 600,
              display: 'inline-flex',
              alignItems: 'center',
              gap: '6px'
            }}
          >
            <Calculator size={14} color="var(--accent)" /> Full ADES Calculator
          </Link>
          {allStudentCourseRows.length > 0 && (
            <button
              type="button"
              onClick={handleExportExcel}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '6px',
                fontSize: '12.5px',
                padding: '8px 14px',
                background: '#0ea5e9',
                color: 'white',
                border: 'none',
                borderRadius: '6px',
                fontWeight: 700,
                cursor: 'pointer'
              }}
            >
              <Download size={14} /> Download Student Excel (.xlsx)
            </button>
          )}
        </div>
      </div>

      {/* Optional Sync Banner from Course-Wise Session */}
      {sourceDatasets.length === 0 && availableSnapshot?.sourceDatasets?.length > 0 && (
        <div
          style={{
            marginBottom: '14px',
            padding: '10px 14px',
            borderRadius: '8px',
            background: 'rgba(14, 165, 233, 0.1)',
            border: '1px solid rgba(14, 165, 233, 0.35)',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            flexWrap: 'wrap',
            gap: '10px',
            fontSize: '12.5px'
          }}
        >
          <span>
            <strong>Session Data Available:</strong> {availableSnapshot.uploadedFiles?.join(', ') || 'Loaded ADES file'} from Course-Wise Pass Simulation.
          </span>
          <button
            type="button"
            onClick={() => applySnapshot(availableSnapshot)}
            style={{
              padding: '5px 12px',
              borderRadius: '6px',
              border: 'none',
              background: '#0ea5e9',
              color: 'white',
              fontWeight: 700,
              fontSize: '12px',
              cursor: 'pointer'
            }}
          >
            Load Session Data to Compare
          </button>
        </div>
      )}

      {/* Upload & Options Card */}
      <div style={{ background: 'var(--panel)', padding: '18px 20px', borderRadius: '10px', border: '1px solid var(--line)', marginBottom: '16px' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px', marginBottom: '12px' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', fontWeight: 700, fontSize: '14px' }}>
            <FileSpreadsheet size={18} color="#0ea5e9" />
            <span>Upload ADES Assessment File or Calculated Result Workbook</span>
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: '14px', flexWrap: 'wrap' }}>
            <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12px', fontWeight: 600, cursor: 'pointer', color: 'var(--ink)' }}>
              <Sliders size={13} color="#0ea5e9" />
              <input
                type="checkbox"
                checked={allowPrOnlyModeration}
                onChange={(e) => { setAllowPrOnlyModeration(e.target.checked); setCurrentPage(1); }}
              />
              Allow Moderation on PR-Only Courses
            </label>

            {uploadedFiles.length > 0 && (
              <button
                type="button"
                onClick={handleReset}
                style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: '4px',
                  padding: '5px 10px',
                  borderRadius: '6px',
                  border: '1px solid #fecaca',
                  background: 'transparent',
                  color: '#dc2626',
                  fontSize: '12px',
                  fontWeight: 600,
                  cursor: 'pointer'
                }}
              >
                <Trash2 size={13} /> Clear
              </button>
            )}
          </div>
        </div>

        <label
          onDragOver={(e) => { e.preventDefault(); e.stopPropagation(); setIsDragging(true); }}
          onDragLeave={(e) => { e.preventDefault(); e.stopPropagation(); setIsDragging(false); }}
          onDrop={handleDrop}
          style={{
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            gap: '12px',
            border: `2px dashed ${isDragging ? '#0ea5e9' : 'var(--line)'}`,
            borderRadius: '10px',
            padding: allStudentCourseRows.length > 0 ? '14px 18px' : '32px 24px',
            cursor: 'pointer',
            background: isDragging ? 'rgba(14, 165, 233, 0.08)' : 'var(--bg)',
            transition: 'all 0.2s',
            textAlign: 'center'
          }}
        >
          <input type="file" multiple accept=".xlsx,.xls,.xlsm,.csv,.zip" onChange={handleFileUpload} style={{ display: 'none' }} />
          <Upload size={allStudentCourseRows.length > 0 ? 18 : 26} color="#0ea5e9" />
          <div style={{ textAlign: allStudentCourseRows.length > 0 ? 'left' : 'center' }}>
            <div style={{ fontWeight: 700, fontSize: '13.5px', color: 'var(--ink)' }}>
              {isProcessing
                ? 'Processing workbook...'
                : uploadedFiles.length > 0
                  ? `Loaded: ${uploadedFiles.join(', ')} — Click or drop to replace`
                  : 'Click to browse or drag & drop ADES Excel / CSV / ZIP file(s)'}
            </div>
            <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '2px' }}>
              Generates Student-Wise Summary and Student × Course +0 to +10 matrix
            </div>
          </div>
        </label>

        {sheetNames.length > 1 && (
          <div style={{ marginTop: '10px', display: 'flex', alignItems: 'center', gap: '8px', fontSize: '12px' }}>
            <span style={{ color: 'var(--muted)', fontWeight: 600 }}>Active Sheet:</span>
            <select
              value={selectedSheet}
              onChange={(e) => handleSheetChange(e.target.value)}
              style={{ padding: '4px 8px', borderRadius: '6px', border: '1px solid var(--line)', fontSize: '12px', fontWeight: 600 }}
            >
              {sheetNames.map((s) => (
                <option key={s} value={s}>{s}</option>
              ))}
            </select>
          </div>
        )}

        {/* Exception Sheets Grid */}
        <div style={{ marginTop: '14px', paddingTop: '14px', borderTop: '1px solid var(--line)' }}>
          <div style={{ fontSize: '12px', fontWeight: 700, color: 'var(--ink)', marginBottom: '8px' }}>
            Optional Exception Sheets (Applied to Student Records &amp; Excel Export)
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(260px, 1fr))', gap: '10px' }}>
            <div style={{ background: 'rgba(239, 68, 68, 0.05)', border: '1px solid rgba(239, 68, 68, 0.25)', borderRadius: '8px', padding: '10px 12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontWeight: 700, fontSize: '12.5px', color: '#dc2626' }}>
                  <UserX size={14} /> Absent Mark Entry
                </span>
                {absentList.length > 0 && (
                  <span style={{ fontSize: '11px', fontWeight: 700, padding: '2px 7px', borderRadius: '10px', background: 'rgba(239, 68, 68, 0.14)', color: '#dc2626' }}>
                    {absentList.length} loaded
                  </span>
                )}
              </div>
              <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                {absentFileNames.length > 0 ? `Files: ${absentFileNames.join(', ')}` : 'Flags PRN/Seat + Course as Ab.'}
              </div>
              <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', padding: '4px 10px', borderRadius: '6px', background: '#ef4444', color: 'white', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}>
                  <Upload size={12} /> {absentList.length > 0 ? 'Replace' : 'Upload Absent'}
                  <input type="file" multiple accept=".xlsx,.xls,.csv" onChange={handleAbsentExcelUpload} style={{ display: 'none' }} />
                </label>
                <button
                  type="button"
                  onClick={() => XLSX.writeFile(createAbsentTemplateWorkbook(), 'absent_report_template.xlsx')}
                  style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 9px', borderRadius: '6px', border: '1px solid rgba(239, 68, 68, 0.35)', background: 'transparent', color: '#dc2626', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}
                >
                  <Download size={12} /> Template
                </button>
                {absentList.length > 0 && (
                  <button
                    type="button"
                    onClick={() => { setAbsentMap(null); setAbsentList([]); setAbsentFileNames([]); setCurrentPage(1); }}
                    style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 8px', borderRadius: '6px', border: '1px solid var(--line)', background: 'transparent', color: 'var(--muted)', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}
                  >
                    <Trash2 size={12} /> Clear
                  </button>
                )}
              </div>
            </div>

            <div style={{ background: 'rgba(249, 115, 22, 0.05)', border: '1px solid rgba(249, 115, 22, 0.25)', borderRadius: '8px', padding: '10px 12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontWeight: 700, fontSize: '12.5px', color: '#ea580c' }}>
                  <AlertTriangle size={14} /> Malpractice Record Entry
                </span>
                {malpracticeList.length > 0 && (
                  <span style={{ fontSize: '11px', fontWeight: 700, padding: '2px 7px', borderRadius: '10px', background: 'rgba(249, 115, 22, 0.14)', color: '#ea580c' }}>
                    {malpracticeList.length} loaded
                  </span>
                )}
              </div>
              <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                {malpracticeFileNames.length > 0 ? `Files: ${malpracticeFileNames.join(', ')}` : 'Flags PRN/Seat + Course as MP.'}
              </div>
              <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', padding: '4px 10px', borderRadius: '6px', background: '#f97316', color: 'white', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}>
                  <Upload size={12} /> {malpracticeList.length > 0 ? 'Replace' : 'Upload Malpractice'}
                  <input type="file" multiple accept=".xlsx,.xls,.csv" onChange={handleMalpracticeExcelUpload} style={{ display: 'none' }} />
                </label>
                <button
                  type="button"
                  onClick={() => XLSX.writeFile(createMalpracticeTemplateWorkbook(), 'malpractice_report_template.xlsx')}
                  style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 9px', borderRadius: '6px', border: '1px solid rgba(249, 115, 22, 0.35)', background: 'transparent', color: '#ea580c', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}
                >
                  <Download size={12} /> Template
                </button>
                {malpracticeList.length > 0 && (
                  <button
                    type="button"
                    onClick={() => { setMalpracticeMap(null); setMalpracticeList([]); setMalpracticeFileNames([]); setCurrentPage(1); }}
                    style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 8px', borderRadius: '6px', border: '1px solid var(--line)', background: 'transparent', color: 'var(--muted)', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}
                  >
                    <Trash2 size={12} /> Clear
                  </button>
                )}
              </div>
            </div>

            <div style={{ background: 'rgba(147, 51, 234, 0.05)', border: '1px solid rgba(147, 51, 234, 0.25)', borderRadius: '8px', padding: '10px 12px', display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontWeight: 700, fontSize: '12.5px', color: '#9333ea' }}>
                  <PauseCircle size={14} /> Heldback Record Entry
                </span>
                {heldbackList.length > 0 && (
                  <span style={{ fontSize: '11px', fontWeight: 700, padding: '2px 7px', borderRadius: '10px', background: 'rgba(147, 51, 234, 0.14)', color: '#9333ea' }}>
                    {heldbackList.length} loaded
                  </span>
                )}
              </div>
              <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                {heldbackFileNames.length > 0 ? `Files: ${heldbackFileNames.join(', ')}` : 'Applies term or paper heldbacks.'}
              </div>
              <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', padding: '4px 10px', borderRadius: '6px', background: '#9333ea', color: 'white', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}>
                  <Upload size={12} /> {heldbackList.length > 0 ? 'Replace' : 'Upload Heldback'}
                  <input type="file" multiple accept=".xlsx,.xls,.csv" onChange={handleHeldbackExcelUpload} style={{ display: 'none' }} />
                </label>
                <button
                  type="button"
                  onClick={() => XLSX.writeFile(createHeldbackTemplateWorkbook(), 'heldback_report_template.xlsx')}
                  style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 9px', borderRadius: '6px', border: '1px solid rgba(147, 51, 234, 0.35)', background: 'transparent', color: '#9333ea', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}
                >
                  <Download size={12} /> Template
                </button>
                {heldbackList.length > 0 && (
                  <button
                    type="button"
                    onClick={() => { setHeldbackMap(null); setHeldbackList([]); setHeldbackFileNames([]); setCurrentPage(1); }}
                    style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 8px', borderRadius: '6px', border: '1px solid var(--line)', background: 'transparent', color: 'var(--muted)', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}
                  >
                    <Trash2 size={12} /> Clear
                  </button>
                )}
              </div>
            </div>
          </div>
        </div>

        {statusMsg && (
          <div
            style={{
              marginTop: '10px',
              padding: '8px 12px',
              borderRadius: '6px',
              fontSize: '12px',
              fontWeight: 600,
              background:
                statusMsg.type === 'error'
                  ? 'rgba(239, 68, 68, 0.1)'
                  : statusMsg.type === 'warning'
                    ? 'rgba(245, 158, 11, 0.12)'
                    : statusMsg.type === 'success'
                      ? 'rgba(16, 185, 129, 0.12)'
                      : 'rgba(59, 130, 246, 0.1)',
              color:
                statusMsg.type === 'error'
                  ? '#dc2626'
                  : statusMsg.type === 'warning'
                    ? '#b45309'
                    : statusMsg.type === 'success'
                      ? '#047857'
                      : '#2563eb'
            }}
          >
            {statusMsg.text}
          </div>
        )}
      </div>

      {/* Simulation Dashboard */}
      {allStudentCourseRows.length > 0 && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '14px' }}>
          {/* Comparison Level Bar + View Switcher */}
          <div style={{ background: 'var(--panel)', padding: '12px 14px', borderRadius: '8px', border: '1px solid var(--line)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px' }}>
            {/* View Tabs */}
            <div style={{ display: 'inline-flex', background: 'var(--bg)', padding: '3px', borderRadius: '8px', border: '1px solid var(--line)' }}>
              <button
                type="button"
                onClick={() => { setViewMode('comparison'); setCurrentPage(1); }}
                style={{
                  padding: '6px 12px',
                  borderRadius: '6px',
                  border: 'none',
                  fontSize: '12px',
                  fontWeight: 700,
                  cursor: 'pointer',
                  background: viewMode === 'comparison' ? '#0ea5e9' : 'transparent',
                  color: viewMode === 'comparison' ? 'white' : 'var(--muted)'
                }}
              >
                Student × Course Matrix ({filteredStudentCourseRows.length})
              </button>
              <button
                type="button"
                onClick={() => { setViewMode('summary'); setCurrentPage(1); }}
                style={{
                  padding: '6px 12px',
                  borderRadius: '6px',
                  border: 'none',
                  fontSize: '12px',
                  fontWeight: 700,
                  cursor: 'pointer',
                  background: viewMode === 'summary' ? '#0ea5e9' : 'transparent',
                  color: viewMode === 'summary' ? 'white' : 'var(--muted)'
                }}
              >
                Student Summary ({studentSummaries.length})
              </button>
            </div>

            {/* Side-by-Side Comparison Controls */}
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap', fontSize: '12px' }}>
              <GitCompare size={15} color="#0ea5e9" />
              <span style={{ fontWeight: 700, color: 'var(--ink)' }}>Compare:</span>
              <select
                aria-label="Compare Moderation Level A"
                value={compareLevelA}
                onChange={(e) => { setCompareLevelA(Number(e.target.value)); setCurrentPage(1); }}
                style={{ padding: '5px 8px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', fontSize: '12px', fontWeight: 600 }}
              >
                {Array.from({ length: 11 }, (_, m) => (
                  <option key={m} value={m}>+{m} Mod</option>
                ))}
              </select>
              <span style={{ color: 'var(--muted)', fontWeight: 700 }}>vs</span>
              <select
                aria-label="Compare Moderation Level B"
                value={compareLevelB}
                onChange={(e) => { setCompareLevelB(Number(e.target.value)); setCurrentPage(1); }}
                style={{ padding: '5px 8px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', fontSize: '12px', fontWeight: 600 }}
              >
                {Array.from({ length: 11 }, (_, m) => (
                  <option key={m} value={m}>+{m} Mod</option>
                ))}
              </select>
              <button
                type="button"
                onClick={() => { setCompareLevelA(0); setCompareLevelB(5); }}
                style={{ padding: '4px 8px', borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--bg)', fontSize: '11px', fontWeight: 600, cursor: 'pointer' }}
              >
                0 vs +5
              </button>
              <button
                type="button"
                onClick={() => { setCompareLevelA(0); setCompareLevelB(10); }}
                style={{ padding: '4px 8px', borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--bg)', fontSize: '11px', fontWeight: 600, cursor: 'pointer' }}
              >
                0 vs +10
              </button>
            </div>
          </div>

          {/* Search & Filters */}
          <div style={{ background: 'var(--panel)', padding: '12px 14px', borderRadius: '8px', border: '1px solid var(--line)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
              <div style={{ position: 'relative', width: '240px' }}>
                <Search size={14} style={{ position: 'absolute', left: '9px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                <input
                  type="text"
                  placeholder="Search PRN, Seat, Name, Course..."
                  value={searchQuery}
                  onChange={(e) => { setSearchQuery(e.target.value); setCurrentPage(1); }}
                  style={{ width: '100%', padding: '6px 26px 6px 28px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)' }}
                />
                {searchQuery && (
                  <X
                    size={13}
                    onClick={() => { setSearchQuery(''); setCurrentPage(1); }}
                    style={{ position: 'absolute', right: '8px', top: '50%', transform: 'translateY(-50%)', cursor: 'pointer', color: 'var(--muted)' }}
                  />
                )}
              </div>

              {distinctPrograms.length > 1 && (
                <select
                  value={programFilter}
                  onChange={(e) => { setProgramFilter(e.target.value); setCurrentPage(1); }}
                  style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', maxWidth: '240px' }}
                >
                  <option value="ALL">All Programs ({distinctPrograms.length})</option>
                  {distinctPrograms.map((p) => (
                    <option key={p} value={p}>{p}</option>
                  ))}
                </select>
              )}

              {distinctCourses.length > 1 && (
                <select
                  value={courseFilter}
                  onChange={(e) => { setCourseFilter(e.target.value); setCurrentPage(1); }}
                  style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', maxWidth: '250px' }}
                >
                  <option value="ALL">All Courses ({distinctCourses.length})</option>
                  {distinctCourses.map(([code, label]) => (
                    <option key={code} value={code}>{label}</option>
                  ))}
                </select>
              )}

              <select
                aria-label="Filter by outcome"
                value={outcomeFilter}
                onChange={(e) => { setOutcomeFilter(e.target.value); setCurrentPage(1); }}
                style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)' }}
              >
                <option value="ALL">All Outcomes</option>
                <option value="RESCUED_AB">Rescued between +{compareLevelA} &amp; +{compareLevelB}</option>
                <option value="RESCUED_ANY">Rescued by Moderation (+1 to +10)</option>
                <option value="RAW_PASS">Normal Pass (0 Mod)</option>
                <option value="FAIL_AT_B">Fails at +{compareLevelB}</option>
                <option value="EXCEPTIONS">Exceptions (Ab / MP / Heldback / Held)</option>
              </select>
            </div>

            <div style={{ fontSize: '11.5px', color: 'var(--muted)', fontWeight: 600 }}>
              {studentSummaries.length} students · {filteredStudentCourseRows.length} course attempts
            </div>
          </div>

          {/* Comparative KPI Cards */}
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(150px, 1fr))', gap: '10px' }}>
            <div style={{ background: 'var(--panel)', padding: '10px 12px', borderRadius: '8px', border: '1px solid var(--line)' }}>
              <div style={{ fontSize: '10.5px', color: 'var(--muted)', fontWeight: 600 }}>Students / Papers</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: 'var(--ink)', marginTop: '2px' }}>{comparisonStats.studentsTotal}</div>
              <div style={{ fontSize: '10.5px', color: 'var(--muted)' }}>{comparisonStats.attemptsTotal} paper attempts</div>
            </div>

            <div style={{ background: 'rgba(59, 130, 246, 0.08)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(59, 130, 246, 0.25)' }}>
              <div style={{ fontSize: '10.5px', color: '#3b82f6', fontWeight: 600 }}>Full Pass (+{compareLevelA})</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#3b82f6', marginTop: '2px' }}>{comparisonStats.fullPassAtA}</div>
              <div style={{ fontSize: '10.5px', color: '#3b82f6' }}>{comparisonStats.studentFullPassPct(compareLevelA)}% · {comparisonStats.attemptPassAtA} papers</div>
            </div>

            <div style={{ background: 'rgba(16, 185, 129, 0.1)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(16, 185, 129, 0.3)' }}>
              <div style={{ fontSize: '10.5px', color: '#10b981', fontWeight: 600 }}>Full Pass (+{compareLevelB})</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#10b981', marginTop: '2px' }}>{comparisonStats.fullPassAtB}</div>
              <div style={{ fontSize: '10.5px', color: '#10b981', fontWeight: 600 }}>
                {comparisonStats.studentFullPassPct(compareLevelB)}% ({comparisonStats.fullPassGain >= 0 ? `+${comparisonStats.fullPassGain}` : comparisonStats.fullPassGain} students)
              </div>
            </div>

            <div style={{ background: 'rgba(14, 165, 233, 0.1)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(14, 165, 233, 0.3)' }}>
              <div style={{ fontSize: '10.5px', color: '#0284c7', fontWeight: 600 }}>Rescued (+{compareLevelA} → +{compareLevelB})</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#0284c7', marginTop: '2px' }}>+{comparisonStats.newlyPassedAttempts}</div>
              <div style={{ fontSize: '10.5px', color: '#0284c7' }}>papers ({comparisonStats.newlyFullPassedStudents} full-pass students)</div>
            </div>

            <div style={{ background: 'rgba(239, 68, 68, 0.08)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(239, 68, 68, 0.25)' }}>
              <div style={{ fontSize: '10.5px', color: '#ef4444', fontWeight: 600 }}>Absent (Ab)</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#ef4444', marginTop: '2px' }}>{comparisonStats.absentCount}</div>
              <div style={{ fontSize: '10.5px', color: '#ef4444' }}>Excluded papers</div>
            </div>

            <div style={{ background: 'rgba(249, 115, 22, 0.08)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(249, 115, 22, 0.25)' }}>
              <div style={{ fontSize: '10.5px', color: '#f97316', fontWeight: 600 }}>Malpractice (MP)</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#f97316', marginTop: '2px' }}>{comparisonStats.malpracticeCount}</div>
              <div style={{ fontSize: '10.5px', color: '#f97316' }}>Excluded papers</div>
            </div>

            <div style={{ background: 'rgba(147, 51, 234, 0.08)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(147, 51, 234, 0.25)' }}>
              <div style={{ fontSize: '10.5px', color: '#9333ea', fontWeight: 600 }}>Heldback / Missing</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#9333ea', marginTop: '2px' }}>{comparisonStats.heldbackCount}</div>
              <div style={{ fontSize: '10.5px', color: '#9333ea' }}>{comparisonStats.heldMissingCount} missing comp.</div>
            </div>
          </div>

          {/* Main Data Table */}
          {viewMode === 'comparison' ? (
            <div style={{ overflow: 'auto', maxHeight: '62vh', border: '1px solid var(--line)', borderRadius: '8px', background: 'var(--panel)' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '11.5px' }}>
                <thead style={{ position: 'sticky', top: 0, background: 'var(--bg)', zIndex: 10, borderBottom: '2px solid var(--line)' }}>
                  <tr>
                    <th style={{ padding: '9px 10px', textAlign: 'left', color: 'var(--muted)' }}>PRN / Seat</th>
                    <th style={{ padding: '9px 10px', textAlign: 'left', color: 'var(--muted)' }}>Student Name</th>
                    <th style={{ padding: '9px 10px', textAlign: 'left', color: 'var(--muted)' }}>Course</th>
                    <th style={{ padding: '9px 8px', textAlign: 'center', color: 'var(--muted)' }}>ESE (Min)</th>
                    <th style={{ padding: '9px 8px', textAlign: 'center', color: 'var(--muted)' }}>CE</th>
                    <th style={{ padding: '9px 8px', textAlign: 'center', color: 'var(--muted)' }}>Total (Min)</th>
                    <th style={{ padding: '9px 8px', textAlign: 'center', color: 'var(--muted)' }}>Status / Need</th>
                    {Array.from({ length: 11 }, (_, m) => {
                      const isA = m === compareLevelA;
                      const isB = m === compareLevelB;
                      return (
                        <th
                          key={m}
                          style={{
                            padding: '9px 5px',
                            textAlign: 'center',
                            width: '36px',
                            color: isB ? '#10b981' : isA ? '#3b82f6' : 'var(--muted)',
                            background: isB ? 'rgba(16, 185, 129, 0.1)' : isA ? 'rgba(59, 130, 246, 0.1)' : 'transparent',
                            fontWeight: isA || isB ? 700 : 600
                          }}
                        >
                          +{m}
                        </th>
                      );
                    })}
                    <th style={{ padding: '9px 10px', textAlign: 'center', color: '#0284c7', background: 'rgba(14, 165, 233, 0.08)' }}>
                      +{compareLevelA} → +{compareLevelB}
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {pagedList.length === 0 ? (
                    <tr>
                      <td colSpan={19} style={{ padding: '32px', textAlign: 'center', color: 'var(--muted)' }}>
                        No student-course rows match the active filters.
                      </td>
                    </tr>
                  ) : (
                    pagedList.map((r, idx) => {
                      const isRescuedAB = !r.passAtMod[compareLevelA] && r.passAtMod[compareLevelB];
                      return (
                        <tr
                          key={r.id}
                          style={{
                            borderBottom: '1px solid var(--line)',
                            background: isRescuedAB
                              ? 'rgba(16, 185, 129, 0.06)'
                              : idx % 2 === 0
                                ? 'transparent'
                                : 'rgba(255, 255, 255, 0.02)'
                          }}
                        >
                          <td style={{ padding: '7px 10px' }}>
                            <div style={{ fontWeight: 700, color: 'var(--ink)' }}>{r.prn || '-'}</div>
                            {r.seat && <div style={{ fontSize: '10px', color: 'var(--muted)' }}>{r.seat}</div>}
                          </td>
                          <td style={{ padding: '7px 10px', color: 'var(--ink)' }}>
                            {r.studentName || <span style={{ color: 'var(--muted)' }}>-</span>}
                          </td>
                          <td style={{ padding: '7px 10px' }}>
                            <div style={{ fontWeight: 600, color: 'var(--ink)' }}>{r.courseCode}</div>
                            <div style={{ fontSize: '10px', color: 'var(--muted)' }}>
                              {r.courseName} ({r.compType})
                            </div>
                          </td>
                          <td style={{ padding: '7px 8px', textAlign: 'center' }}>
                            {r.isExcluded ? (
                              <span style={{ fontWeight: 700, color: r.isAbsent ? '#ef4444' : r.isMalpractice ? '#f97316' : '#9333ea' }}>
                                {r.isAbsent ? 'Ab' : r.isMalpractice ? 'MP' : 'Held'}
                              </span>
                            ) : (
                              <span>
                                <strong>{r.eseObtained}</strong>/{r.eseMax}
                                <div style={{ fontSize: '10px', color: r.eseDeficit > 0 ? '#ef4444' : 'var(--muted)' }}>
                                  Min {r.eseMin}{r.eseDeficit > 0 ? ` (-${r.eseDeficit})` : ''}
                                </div>
                              </span>
                            )}
                          </td>
                          <td style={{ padding: '7px 8px', textAlign: 'center', color: 'var(--muted)' }}>
                            {r.ceObtained}/{r.ceMax}
                          </td>
                          <td style={{ padding: '7px 8px', textAlign: 'center' }}>
                            {r.isExcluded ? (
                              '-'
                            ) : (
                              <span>
                                <strong>{r.courseOverall}</strong>/{r.overallMax}
                                <div style={{ fontSize: '10px', color: r.overallDeficit > 0 ? '#ef4444' : 'var(--muted)' }}>
                                  Min {r.overallMin}{r.overallDeficit > 0 ? ` (-${r.overallDeficit})` : ''}
                                </div>
                              </span>
                            )}
                          </td>
                          <td style={{ padding: '7px 8px', textAlign: 'center' }}>
                            <div style={{ fontWeight: 700, color: r.rawCoursePass ? '#3b82f6' : r.isAbsent ? '#ef4444' : r.isMalpractice ? '#f97316' : r.isHeldback || r.isHeld ? '#9333ea' : '#d97706' }}>
                              {r.statusLabel}
                            </div>
                            <div style={{ fontSize: '10px', color: 'var(--muted)' }}>
                              {r.isExcluded
                                ? 'Excluded'
                                : r.requiredMod === 0
                                  ? '0 needed'
                                  : r.requiredMod !== null
                                    ? `Needs +${r.requiredMod}`
                                    : !r.isEligible
                                      ? 'PR-Only off'
                                      : `Deficit +${r.exactDeficit}`}
                            </div>
                          </td>
                          {Array.from({ length: 11 }, (_, m) => {
                            const tok = r.modCellToken(m);
                            const passed = r.passAtMod[m];
                            const isA = m === compareLevelA;
                            const isB = m === compareLevelB;
                            return (
                              <td
                                key={m}
                                style={{
                                  padding: '6px 4px',
                                  textAlign: 'center',
                                  fontWeight: 700,
                                  fontSize: '10.5px',
                                  background: isB ? 'rgba(16, 185, 129, 0.08)' : isA ? 'rgba(59, 130, 246, 0.08)' : 'transparent',
                                  color: r.isAbsent
                                    ? '#ef4444'
                                    : r.isMalpractice
                                      ? '#f97316'
                                      : r.isHeld
                                        ? '#9333ea'
                                        : passed
                                          ? '#10b981'
                                          : 'var(--muted)'
                                }}
                              >
                                {tok}
                              </td>
                            );
                          })}
                          <td style={{ padding: '7px 10px', textAlign: 'center', background: 'rgba(14, 165, 233, 0.04)' }}>
                            {isRescuedAB ? (
                              <span style={{ padding: '2px 7px', borderRadius: '10px', background: 'rgba(16, 185, 129, 0.16)', color: '#059669', fontWeight: 700, fontSize: '10.5px' }}>
                                Rescued (+{r.requiredMod})
                              </span>
                            ) : r.isExcluded ? (
                              <span style={{ color: 'var(--muted)', fontSize: '10.5px' }}>Excluded</span>
                            ) : r.passAtMod[compareLevelA] ? (
                              <span style={{ color: '#3b82f6', fontWeight: 600, fontSize: '10.5px' }}>Already Pass</span>
                            ) : (
                              <span style={{ color: 'var(--muted)', fontSize: '10.5px' }}>Remains Fail</span>
                            )}
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          ) : (
            <div style={{ overflow: 'auto', maxHeight: '62vh', border: '1px solid var(--line)', borderRadius: '8px', background: 'var(--panel)' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '11.5px' }}>
                <thead style={{ position: 'sticky', top: 0, background: 'var(--bg)', zIndex: 10, borderBottom: '2px solid var(--line)' }}>
                  <tr>
                    <th style={{ padding: '9px 10px', textAlign: 'left', color: 'var(--muted)' }}>Student (PRN / Seat)</th>
                    <th style={{ padding: '9px 8px', textAlign: 'center', color: 'var(--muted)' }}>Courses</th>
                    <th style={{ padding: '9px 8px', textAlign: 'center', color: '#ef4444' }}>Ab</th>
                    <th style={{ padding: '9px 8px', textAlign: 'center', color: '#f97316' }}>MP</th>
                    <th style={{ padding: '9px 8px', textAlign: 'center', color: '#9333ea' }}>HB</th>
                    <th style={{ padding: '9px 8px', textAlign: 'center', color: '#3b82f6' }}>+0</th>
                    {Array.from({ length: 10 }, (_, idx) => {
                      const m = idx + 1;
                      return (
                        <th
                          key={m}
                          style={{
                            padding: '9px 5px',
                            textAlign: 'center',
                            color: m === compareLevelB ? '#10b981' : m === compareLevelA ? '#3b82f6' : 'var(--muted)',
                            background: m === compareLevelB ? 'rgba(16, 185, 129, 0.1)' : m === compareLevelA ? 'rgba(59, 130, 246, 0.1)' : 'transparent'
                          }}
                        >
                          +{m}
                        </th>
                      );
                    })}
                    <th style={{ padding: '9px 10px', textAlign: 'center', color: 'var(--muted)' }}>Full Pass Mod</th>
                    <th style={{ padding: '9px 10px', textAlign: 'center', color: '#0284c7' }}>+{compareLevelA} → +{compareLevelB}</th>
                  </tr>
                </thead>
                <tbody>
                  {pagedList.length === 0 ? (
                    <tr>
                      <td colSpan={18} style={{ padding: '32px', textAlign: 'center', color: 'var(--muted)' }}>
                        No student summaries match the active filters.
                      </td>
                    </tr>
                  ) : (
                    pagedList.map((stu) => {
                      const isExpanded = expandedStudentKeys.has(stu.studentKey);
                      const newlyFull = !stu.allPassedAtMod[compareLevelA] && stu.allPassedAtMod[compareLevelB];
                      return (
                        <Fragment key={stu.studentKey}>
                          <tr
                            onClick={() => toggleExpandStudent(stu.studentKey)}
                            style={{
                              borderBottom: '1px solid var(--line)',
                              cursor: 'pointer',
                              background: newlyFull ? 'rgba(16, 185, 129, 0.06)' : 'transparent'
                            }}
                          >
                            <td style={{ padding: '8px 10px' }}>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                                {isExpanded ? <ChevronDown size={14} /> : <ChevronRight size={14} />}
                                <div>
                                  <div style={{ fontWeight: 700, color: 'var(--ink)' }}>
                                    {stu.prn || stu.seat} {stu.studentName ? `· ${stu.studentName}` : ''}
                                  </div>
                                  <div style={{ fontSize: '10px', color: 'var(--muted)' }}>
                                    {stu.seat && stu.prn ? `${stu.seat} · ` : ''}{stu.program}
                                  </div>
                                </div>
                              </div>
                            </td>
                            <td style={{ padding: '8px', textAlign: 'center', fontWeight: 700 }}>{stu.totalCourses}</td>
                            <td style={{ padding: '8px', textAlign: 'center', color: stu.absentCourses > 0 ? '#ef4444' : 'var(--muted)' }}>{stu.absentCourses}</td>
                            <td style={{ padding: '8px', textAlign: 'center', color: stu.malpracticeCourses > 0 ? '#f97316' : 'var(--muted)' }}>{stu.malpracticeCourses}</td>
                            <td style={{ padding: '8px', textAlign: 'center', color: stu.heldbackCourses > 0 ? '#9333ea' : 'var(--muted)' }}>{stu.heldbackCourses}</td>
                            {Array.from({ length: 11 }, (_, m) => (
                              <td
                                key={m}
                                style={{
                                  padding: '8px 5px',
                                  textAlign: 'center',
                                  fontWeight: stu.allPassedAtMod[m] ? 700 : 500,
                                  color: stu.allPassedAtMod[m] ? '#10b981' : 'var(--muted)',
                                  background: m === compareLevelB ? 'rgba(16, 185, 129, 0.06)' : m === compareLevelA ? 'rgba(59, 130, 246, 0.06)' : 'transparent'
                                }}
                              >
                                {stu.passedCoursesAtMod[m]}/{stu.totalCourses}
                              </td>
                            ))}
                            <td style={{ padding: '8px 10px', textAlign: 'center', fontWeight: 700 }}>
                              {stu.excludedCourses > 0 ? (
                                <span style={{ color: '#ef4444' }}>Blocked</span>
                              ) : stu.minModForFullPass !== null ? (
                                <span style={{ color: '#10b981' }}>+{stu.minModForFullPass}</span>
                              ) : (
                                <span style={{ color: 'var(--muted)' }}>&gt; +10</span>
                              )}
                            </td>
                            <td style={{ padding: '8px 10px', textAlign: 'center' }}>
                              {newlyFull ? (
                                <span style={{ padding: '2px 7px', borderRadius: '10px', background: 'rgba(16, 185, 129, 0.16)', color: '#059669', fontWeight: 700, fontSize: '10.5px' }}>
                                  Full Pass at +{compareLevelB}
                                </span>
                              ) : stu.allPassedAtMod[compareLevelA] ? (
                                <span style={{ color: '#3b82f6', fontWeight: 600, fontSize: '10.5px' }}>Already All Pass</span>
                              ) : (
                                <span style={{ color: 'var(--muted)', fontSize: '10.5px' }}>Partial / Blocked</span>
                              )}
                            </td>
                          </tr>
                          {isExpanded && (
                            <tr key={`${stu.studentKey}_details`} style={{ background: 'var(--bg)', borderBottom: '1px solid var(--line)' }}>
                              <td colSpan={18} style={{ padding: '8px 16px' }}>
                                <div style={{ fontSize: '11px', fontWeight: 700, marginBottom: '6px', color: 'var(--muted)' }}>
                                  Course Breakdown for {stu.prn || stu.seat}
                                </div>
                                <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                                  {stu.courses.map((c) => (
                                    <div key={c.id} style={{ display: 'flex', justifyContent: 'space-between', flexWrap: 'wrap', gap: '8px', padding: '5px 8px', borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--panel)' }}>
                                      <span>
                                        <strong>{c.courseCode}</strong> {c.courseName}
                                      </span>
                                      <span style={{ color: 'var(--muted)' }}>
                                        ESE: {c.isExcluded ? c.statusLabel : `${c.eseObtained}/${c.eseMax} (Min ${c.eseMin})`} | Overall: {c.isExcluded ? '-' : `${c.courseOverall}/${c.overallMax} (Min ${c.overallMin})`} | Status: <strong>{c.statusLabel}</strong>
                                      </span>
                                    </div>
                                  ))}
                                </div>
                              </td>
                            </tr>
                          )}
                        </Fragment>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          )}

          {/* Pagination */}
          {totalPages > 1 && (
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '12px', color: 'var(--muted)' }}>
              <span>
                Showing {(safePage - 1) * PAGE_SIZE + 1}–{Math.min(safePage * PAGE_SIZE, activeList.length)} of {activeList.length} rows
              </span>
              <div style={{ display: 'flex', gap: '6px' }}>
                <button
                  type="button"
                  disabled={safePage <= 1}
                  onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                  style={{ padding: '4px 10px', borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--panel)', cursor: safePage <= 1 ? 'not-allowed' : 'pointer' }}
                >
                  Prev
                </button>
                <span style={{ padding: '4px 8px', fontWeight: 700, color: 'var(--ink)' }}>
                  Page {safePage} / {totalPages}
                </span>
                <button
                  type="button"
                  disabled={safePage >= totalPages}
                  onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                  style={{ padding: '4px 10px', borderRadius: '5px', border: '1px solid var(--line)', background: 'var(--panel)', cursor: safePage >= totalPages ? 'not-allowed' : 'pointer' }}
                >
                  Next
                </button>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
};

export default AdesStudentSimulationPage;
