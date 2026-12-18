import { useState, useMemo, useEffect, useRef, useCallback } from 'react';
import { Link, useLocation } from 'react-router-dom';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import {
  ArrowLeft,
  TrendingUp,
  Users,
  Download,
  Upload,
  Search,
  X,
  Sparkles,
  FileSpreadsheet,
  FileText,
  Layers,
  Sliders,
  Calculator,
  Trash2,
  UserX,
  AlertTriangle,
  PauseCircle
} from 'lucide-react';
import {
  parseSheetWithHeaderScan,
  buildSimulationRecordsFromRows,
  computeCourseSimulationData,
  computeSimulationTotals,
  buildSimulationExportWorkbook,
  computeStudentSummarySimulationData,
  computeStudentCourseSimulationData,
  buildStudentSimulationExportWorkbook,
  buildAbsentLookup,
  buildMalpracticeLookup,
  buildHeldbackLookup,
  createAbsentTemplateWorkbook,
  createMalpracticeTemplateWorkbook,
  createHeldbackTemplateWorkbook,
  parseExceptionFiles,
  normalizeKey,
  inferOfficialExamTitle,
  groupCoursesBySubject
} from '../utils/adesSimulationHelpers';
import { downloadGuidedExcelTemplate, EXCEL_IMPORT_TEMPLATES } from '../utils/excelTemplateBuilder';
import {
  generateOfficialCourseStatisticsPdf,
  generateSubjectCourseStatisticsPdf
} from '../utils/adesCourseReportPdf';
import StudentWiseSimulationPanel from '../components/StudentWiseSimulationPanel';

const AdesPassSimulationPage = () => {
  const location = useLocation();
  const [isProcessing, setIsProcessing] = useState(false);
  const [statusMsg, setStatusMsg] = useState(null); // { text, type: 'info'|'success'|'warning'|'error' }
  const [uploadedFiles, setUploadedFiles] = useState([]);
  const [workbook, setWorkbook] = useState(null);
  const [sheetNames, setSheetNames] = useState([]);
  const [selectedSheet, setSelectedSheet] = useState('');
  const [sourceDatasets, setSourceDatasets] = useState([]); // Array<{ rows, headerMap }>
  const [absentMap, setAbsentMap] = useState(null);
  const [absentList, setAbsentList] = useState([]);
  const [absentFileNames, setAbsentFileNames] = useState([]);
  const [malpracticeMap, setMalpracticeMap] = useState(null);
  const [malpracticeList, setMalpracticeList] = useState([]);
  const [malpracticeFileNames, setMalpracticeFileNames] = useState([]);
  const [heldbackMap, setHeldbackMap] = useState(null);
  const [heldbackList, setHeldbackList] = useState([]);
  const [heldbackFileNames, setHeldbackFileNames] = useState([]);
  const [activeTab, setActiveTab] = useState(() => {
    const params = new URLSearchParams(location.search);
    return params.get('tab') === 'student' ? 'student' : 'course';
  });
  const [compareLevelA, setCompareLevelA] = useState(0);
  const [compareLevelB, setCompareLevelB] = useState(5);
  const [simSearchQuery, setSimSearchQuery] = useState('');
  const [programFilter, setProgramFilter] = useState('ALL');
  const [reportExamTitle, setReportExamTitle] = useState('');
  const [reportLayout, setReportLayout] = useState('per-course');
  const [selectedSubject, setSelectedSubject] = useState('ALL');
  const [subjectPdfLayout, setSubjectPdfLayout] = useState('compact');
  const [allowPrOnlyModeration, setAllowPrOnlyModeration] = useState(false);
  const [isDragging, setIsDragging] = useState(false);

  const studentExportRef = useRef({ studentSummaries: null, filteredStudentCourseRows: null });
  const handleStudentFilteredChange = useCallback((payload) => {
    studentExportRef.current = payload;
  }, []);

  useEffect(() => {
    const params = new URLSearchParams(location.search);
    if (params.get('tab') === 'student') {
      setActiveTab('student');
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
      let totalEvaluatedRows = 0;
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
                totalEvaluatedRows += bestParsed.rows.length;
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
              totalEvaluatedRows += bestParsed.rows.length;
            }
          }
          fileNames.push(file.name);
        }
      }

      if (nextDatasets.length === 0 || totalEvaluatedRows === 0) {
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
      setSimSearchQuery('');
      setStatusMsg({
        text: `Loaded ${estimatedCount.toLocaleString()} student-course records from ${fileNames.join(', ')}.`,
        type: 'success'
      });
    } catch (err) {
      console.error('ADES Pass Simulation upload failed:', err);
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
      setStatusMsg({
        text: `Loaded ${list.length} Absent Mark Entry record(s) from ${names.join(', ')}.`,
        type: 'success'
      });
    } catch (err) {
      console.error('Absent report upload error:', err);
      setStatusMsg({ text: `Failed to parse Absent Entry file: ${err.message}`, type: 'error' });
    } finally {
      if (e.target) e.target.value = '';
    }
  };

  const handleClearAbsentData = () => {
    setAbsentMap(null);
    setAbsentList([]);
    setAbsentFileNames([]);
    setStatusMsg({ text: 'Cleared Absent Mark Entry records.', type: 'info' });
  };

  const handleDownloadAbsentTemplate = () => {
    const wb = createAbsentTemplateWorkbook();
    XLSX.writeFile(wb, 'absent_report_template.xlsx');
  };

  const handleMalpracticeExcelUpload = async (e) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    try {
      const { map, list, names } = await parseExceptionFiles(files, buildMalpracticeLookup);
      setMalpracticeMap(map);
      setMalpracticeList(list);
      setMalpracticeFileNames(names);
      setStatusMsg({
        text: `Loaded ${list.length} Malpractice Record Entry item(s) from ${names.join(', ')}.`,
        type: 'success'
      });
    } catch (err) {
      console.error('Malpractice report upload error:', err);
      setStatusMsg({ text: `Failed to parse Malpractice Entry file: ${err.message}`, type: 'error' });
    } finally {
      if (e.target) e.target.value = '';
    }
  };

  const handleClearMalpracticeData = () => {
    setMalpracticeMap(null);
    setMalpracticeList([]);
    setMalpracticeFileNames([]);
    setStatusMsg({ text: 'Cleared Malpractice Record Entry data.', type: 'info' });
  };

  const handleDownloadMalpracticeTemplate = () => {
    const wb = createMalpracticeTemplateWorkbook();
    XLSX.writeFile(wb, 'malpractice_report_template.xlsx');
  };

  const handleHeldbackExcelUpload = async (e) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    try {
      const { map, list, names } = await parseExceptionFiles(files, buildHeldbackLookup);
      setHeldbackMap(map);
      setHeldbackList(list);
      setHeldbackFileNames(names);
      setStatusMsg({
        text: `Loaded ${list.length} Heldback Record Entry item(s) from ${names.join(', ')}.`,
        type: 'success'
      });
    } catch (err) {
      console.error('Heldback report upload error:', err);
      setStatusMsg({ text: `Failed to parse Heldback Entry file: ${err.message}`, type: 'error' });
    } finally {
      if (e.target) e.target.value = '';
    }
  };

  const handleClearHeldbackData = () => {
    setHeldbackMap(null);
    setHeldbackList([]);
    setHeldbackFileNames([]);
    setStatusMsg({ text: 'Cleared Heldback Record Entry data.', type: 'info' });
  };

  const handleDownloadHeldbackTemplate = () => {
    const wb = createHeldbackTemplateWorkbook();
    XLSX.writeFile(wb, 'heldback_report_template.xlsx');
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
    setSimSearchQuery('');
    setProgramFilter('ALL');
    setStatusMsg(null);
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

  const courseSimulationData = useMemo(
    () => computeCourseSimulationData(records, allowPrOnlyModeration),
    [records, allowPrOnlyModeration]
  );

  const distinctPrograms = useMemo(() => {
    const set = new Set();
    courseSimulationData.forEach((c) => {
      if (c.program) set.add(c.program);
    });
    return Array.from(set).sort();
  }, [courseSimulationData]);

  const filteredSimulationCourses = useMemo(() => {
    let list = courseSimulationData;
    if (programFilter !== 'ALL') {
      list = list.filter((c) => c.program === programFilter);
    }
    if (simSearchQuery.trim()) {
      const q = simSearchQuery.toLowerCase().trim();
      list = list.filter(
        (c) =>
          c.courseCode.toLowerCase().includes(q) ||
          c.courseName.toLowerCase().includes(q) ||
          c.faculty.toLowerCase().includes(q) ||
          c.program.toLowerCase().includes(q)
      );
    }
    return list;
  }, [courseSimulationData, programFilter, simSearchQuery]);

  const simTotals = useMemo(
    () => computeSimulationTotals(filteredSimulationCourses),
    [filteredSimulationCourses]
  );

  const exportCourseSource = useMemo(
    () => (filteredSimulationCourses.length > 0 ? filteredSimulationCourses : courseSimulationData),
    [filteredSimulationCourses, courseSimulationData]
  );

  const inferredExamTitle = useMemo(
    () => inferOfficialExamTitle(exportCourseSource, programFilter),
    [exportCourseSource, programFilter]
  );

  const subjectGroups = useMemo(
    () => groupCoursesBySubject(exportCourseSource),
    [exportCourseSource]
  );

  const activeSubjectCode = subjectGroups.some((g) => g.subjectCode === selectedSubject)
    ? selectedSubject
    : 'ALL';

  const handleExportOfficialCoursePdf = () => {
    if (!exportCourseSource || exportCourseSource.length === 0) {
      setStatusMsg({ text: 'No course simulation data available for PDF report. Please upload a source file first.', type: 'error' });
      return;
    }
    const result = generateOfficialCourseStatisticsPdf(exportCourseSource, {
      examTitle: reportExamTitle.trim(),
      programFilter,
      layout: reportLayout
    });
    setStatusMsg({
      text: `Downloaded ${result.fileName} (${result.rowCount} course${result.rowCount === 1 ? '' : 's'}, ${result.pageCount} page${result.pageCount === 1 ? '' : 's'}).`,
      type: 'success'
    });
  };

  const handleExportSubjectPdf = () => {
    if (!exportCourseSource || exportCourseSource.length === 0) {
      setStatusMsg({ text: 'No course simulation data available for Subject PDF report. Please upload a source file first.', type: 'error' });
      return;
    }
    const result = generateSubjectCourseStatisticsPdf(exportCourseSource, {
      subjectCode: activeSubjectCode,
      examTitle: reportExamTitle.trim(),
      programFilter,
      layout: subjectPdfLayout
    });
    setStatusMsg({
      text: `Downloaded ${result.fileName} (${result.subjectCount} subject${result.subjectCount === 1 ? '' : 's'}, ${result.rowCount} course${result.rowCount === 1 ? '' : 's'}, ${result.pageCount} page${result.pageCount === 1 ? '' : 's'}).`,
      type: 'success'
    });
  };

  const handleExportAllSubjectsZip = async () => {
    if (!subjectGroups || subjectGroups.length === 0) {
      setStatusMsg({ text: 'No subjects available to bundle into ZIP. Please upload a source file first.', type: 'error' });
      return;
    }
    const zip = new JSZip();
    subjectGroups.forEach((group) => {
      const res = generateSubjectCourseStatisticsPdf(group.courses, {
        subjectCode: group.subjectCode,
        examTitle: reportExamTitle.trim(),
        programFilter,
        layout: subjectPdfLayout,
        autoSave: false
      });
      zip.file(res.fileName, res.doc.output('arraybuffer'));
    });
    const blob = await zip.generateAsync({ type: 'blob' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = 'ADES_Subject_Statistics_PDFs.zip';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    setStatusMsg({
      text: `Downloaded ADES_Subject_Statistics_PDFs.zip (${subjectGroups.length} individual subject PDFs).`,
      type: 'success'
    });
  };

  const handleExportSimulationExcel = () => {
    const exportSource = filteredSimulationCourses.length > 0 ? filteredSimulationCourses : courseSimulationData;
    if (!exportSource || exportSource.length === 0) {
      setStatusMsg({ text: 'No course simulation data available to export. Please upload a source file first.', type: 'error' });
      return;
    }
    const wb = buildSimulationExportWorkbook(exportSource);
    XLSX.writeFile(wb, 'course_wise_pass_simulation.xlsx');
    setStatusMsg({
      text: `Downloaded course_wise_pass_simulation.xlsx (${exportSource.length} courses, +0 to +10 moderation).`,
      type: 'success'
    });
  };

  const handleExportStudentSimulationExcel = () => {
    if (!records || records.length === 0) {
      setStatusMsg({ text: 'No student simulation data available to export. Please upload a source file first.', type: 'error' });
      return;
    }
    const cached = studentExportRef.current;
    const courseRows = cached?.filteredStudentCourseRows?.length
      ? cached.filteredStudentCourseRows
      : computeStudentCourseSimulationData(records, allowPrOnlyModeration);
    const summaries = cached?.studentSummaries?.length
      ? cached.studentSummaries
      : computeStudentSummarySimulationData(courseRows, allowPrOnlyModeration);
    const wb = buildStudentSimulationExportWorkbook(summaries, courseRows, compareLevelA, compareLevelB);
    XLSX.writeFile(wb, 'student_wise_pass_simulation.xlsx');
    setStatusMsg({
      text: `Downloaded student_wise_pass_simulation.xlsx (${summaries.length} students, ${courseRows.length} paper rows).`,
      type: 'success'
    });
  };

  const totalUniqueStudents = useMemo(() => {
    const keys = new Set();
    records.forEach((r, idx) => {
      const k = normalizeKey(r.identifiers?.prn) || normalizeKey(r.identifiers?.seat) || `row_${idx}`;
      keys.add(k);
    });
    return keys.size;
  }, [records]);

  return (
    <div style={{ padding: '28px 32px', maxWidth: '1500px', margin: '0 auto', minHeight: '100vh' }}>
      {/* Top Bar */}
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
            <TrendingUp size={24} color="#10b981" />
            <span>ADES Pass Simulation (+0 to +10)</span>
          </h2>
          <p style={{ margin: '4px 0 0', color: 'var(--muted)', fontSize: '13.5px' }}>
            Compare Course-Wise pass rates and Student-Wise moderation outcomes (+0 to +10) enforcing both 30% ESE &amp; 35% Aggregate pass rules.
          </p>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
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
            <Calculator size={14} color="var(--accent)" /> Full ADES Result Calculator
          </Link>
          {courseSimulationData.length > 0 && (
            <>
              <button
                type="button"
                onClick={handleExportOfficialCoursePdf}
                style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: '6px',
                  fontSize: '12.5px',
                  padding: '8px 14px',
                  background: '#6366f1',
                  color: 'white',
                  border: 'none',
                  borderRadius: '6px',
                  fontWeight: 700,
                  cursor: 'pointer'
                }}
              >
                <FileText size={14} /> Official Report (.pdf)
              </button>
              <button
                type="button"
                onClick={handleExportSimulationExcel}
                style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: '6px',
                  fontSize: '12.5px',
                  padding: '8px 14px',
                  background: activeTab === 'course' ? '#10b981' : 'transparent',
                  color: activeTab === 'course' ? 'white' : '#059669',
                  border: activeTab === 'course' ? 'none' : '1px solid #10b981',
                  borderRadius: '6px',
                  fontWeight: 700,
                  cursor: 'pointer'
                }}
              >
                <Download size={14} /> Download Course Excel (.xlsx)
              </button>
              <button
                type="button"
                onClick={handleExportStudentSimulationExcel}
                style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: '6px',
                  fontSize: '12.5px',
                  padding: '8px 14px',
                  background: activeTab === 'student' ? '#0ea5e9' : 'transparent',
                  color: activeTab === 'student' ? 'white' : '#0284c7',
                  border: activeTab === 'student' ? 'none' : '1px solid #0ea5e9',
                  borderRadius: '6px',
                  fontWeight: 700,
                  cursor: 'pointer'
                }}
              >
                <Download size={14} /> Download Student Excel (.xlsx)
              </button>
            </>
          )}
        </div>
      </div>

      {/* Upload & Options Card */}
      <div style={{ background: 'var(--panel)', padding: '18px 20px', borderRadius: '10px', border: '1px solid var(--line)', marginBottom: '16px' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px', marginBottom: '12px' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', fontWeight: 700, fontSize: '14px' }}>
            <FileSpreadsheet size={18} color="var(--accent)" />
            <span>Upload ADES Assessment File or Calculated Result Workbook</span>
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: '14px', flexWrap: 'wrap' }}>
            <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12px', fontWeight: 600, cursor: 'pointer', color: 'var(--ink)' }}>
              <Sliders size={13} color="var(--accent)" />
              <input
                type="checkbox"
                checked={allowPrOnlyModeration}
                onChange={(e) => setAllowPrOnlyModeration(e.target.checked)}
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
            <button
              type="button"
              onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.adesMainMarks)}
              title="Download guided ADES Marks Source template with 3 sample rows and Instructions_Guide"
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '4px',
                padding: '5px 10px',
                borderRadius: '6px',
                border: '1px solid var(--line)',
                background: 'var(--bg)',
                color: 'var(--ink)',
                fontSize: '12px',
                fontWeight: 600,
                cursor: 'pointer'
              }}
            >
              <FileSpreadsheet size={13} color="#10b981" /> Main Marks Template (.xlsx)
            </button>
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
            border: `2px dashed ${isDragging ? '#10b981' : 'var(--line)'}`,
            borderRadius: '10px',
            padding: courseSimulationData.length > 0 ? '14px 18px' : '36px 24px',
            cursor: 'pointer',
            background: isDragging ? 'rgba(16, 185, 129, 0.08)' : 'var(--bg)',
            transition: 'all 0.2s',
            textAlign: 'center'
          }}
        >
          <input
            type="file"
            multiple
            accept=".xlsx,.xls,.xlsm,.csv,.zip"
            onChange={handleFileUpload}
            style={{ display: 'none' }}
          />
          <Upload size={courseSimulationData.length > 0 ? 18 : 28} color="#10b981" />
          <div style={{ textAlign: courseSimulationData.length > 0 ? 'left' : 'center' }}>
            <div style={{ fontWeight: 700, fontSize: '13.5px', color: 'var(--ink)' }}>
              {isProcessing
                ? 'Processing workbook...'
                : uploadedFiles.length > 0
                  ? `Loaded: ${uploadedFiles.join(', ')} — Click or drop to replace with new file(s)`
                  : 'Click to browse or drag & drop ADES Excel / CSV / ZIP file(s)'}
            </div>
            <div style={{ fontSize: '11.5px', color: 'var(--muted)', marginTop: '2px' }}>
              Supports raw student-component dumps (AM/AT) as well as exported 31-column ADES Result sheets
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

        {/* Exception Sheets Upload Grid (Absent / Malpractice / Heldback) */}
        <div style={{ marginTop: '14px', paddingTop: '14px', borderTop: '1px solid var(--line)' }}>
          <div style={{ fontSize: '12px', fontWeight: 700, color: 'var(--ink)', marginBottom: '8px' }}>
            Optional Exception Sheets (Applied &amp; Included in Pass Simulation &amp; Excel Export)
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(260px, 1fr))', gap: '10px' }}>
            {/* Absent Mark Entry */}
            <div style={{ background: 'rgba(239, 68, 68, 0.05)', border: '1px solid rgba(239, 68, 68, 0.25)', borderRadius: '8px', padding: '10px 12px', display: 'flex', flexDirection: 'column', gap: '8px' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '6px', fontWeight: 700, fontSize: '12.5px', color: '#dc2626' }}>
                  <UserX size={14} /> Absent Mark Entry
                </div>
                {absentList.length > 0 && (
                  <span style={{ fontSize: '11px', fontWeight: 700, padding: '2px 7px', borderRadius: '10px', background: 'rgba(239, 68, 68, 0.14)', color: '#dc2626' }}>
                    {absentList.length} loaded
                  </span>
                )}
              </div>
              <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                {absentFileNames.length > 0
                  ? `Files: ${absentFileNames.join(', ')}`
                  : 'Marks matching PRN/Seat + Course as Ab and excludes from passes.'}
              </div>
              <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', padding: '4px 10px', borderRadius: '6px', background: '#ef4444', color: 'white', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}>
                  <Upload size={12} /> {absentList.length > 0 ? 'Replace' : 'Upload Absent'}
                  <input type="file" multiple accept=".xlsx,.xls,.csv" onChange={handleAbsentExcelUpload} style={{ display: 'none' }} />
                </label>
                <button
                  type="button"
                  onClick={handleDownloadAbsentTemplate}
                  style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 9px', borderRadius: '6px', border: '1px solid rgba(239, 68, 68, 0.35)', background: 'transparent', color: '#dc2626', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}
                >
                  <Download size={12} /> Template
                </button>
                {absentList.length > 0 && (
                  <button
                    type="button"
                    onClick={handleClearAbsentData}
                    style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 8px', borderRadius: '6px', border: '1px solid var(--line)', background: 'transparent', color: 'var(--muted)', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}
                  >
                    <Trash2 size={12} /> Clear
                  </button>
                )}
              </div>
            </div>

            {/* Malpractice Record Entry */}
            <div style={{ background: 'rgba(249, 115, 22, 0.05)', border: '1px solid rgba(249, 115, 22, 0.25)', borderRadius: '8px', padding: '10px 12px', display: 'flex', flexDirection: 'column', gap: '8px' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '6px', fontWeight: 700, fontSize: '12.5px', color: '#ea580c' }}>
                  <AlertTriangle size={14} /> Malpractice Record Entry
                </div>
                {malpracticeList.length > 0 && (
                  <span style={{ fontSize: '11px', fontWeight: 700, padding: '2px 7px', borderRadius: '10px', background: 'rgba(249, 115, 22, 0.14)', color: '#ea580c' }}>
                    {malpracticeList.length} loaded
                  </span>
                )}
              </div>
              <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                {malpracticeFileNames.length > 0
                  ? `Files: ${malpracticeFileNames.join(', ')}`
                  : 'Flags matching PRN/Seat + Course as MP and excludes from passes.'}
              </div>
              <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', padding: '4px 10px', borderRadius: '6px', background: '#f97316', color: 'white', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}>
                  <Upload size={12} /> {malpracticeList.length > 0 ? 'Replace' : 'Upload Malpractice'}
                  <input type="file" multiple accept=".xlsx,.xls,.csv" onChange={handleMalpracticeExcelUpload} style={{ display: 'none' }} />
                </label>
                <button
                  type="button"
                  onClick={handleDownloadMalpracticeTemplate}
                  style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 9px', borderRadius: '6px', border: '1px solid rgba(249, 115, 22, 0.35)', background: 'transparent', color: '#ea580c', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}
                >
                  <Download size={12} /> Template
                </button>
                {malpracticeList.length > 0 && (
                  <button
                    type="button"
                    onClick={handleClearMalpracticeData}
                    style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 8px', borderRadius: '6px', border: '1px solid var(--line)', background: 'transparent', color: 'var(--muted)', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}
                  >
                    <Trash2 size={12} /> Clear
                  </button>
                )}
              </div>
            </div>

            {/* Heldback Record Entry */}
            <div style={{ background: 'rgba(147, 51, 234, 0.05)', border: '1px solid rgba(147, 51, 234, 0.25)', borderRadius: '8px', padding: '10px 12px', display: 'flex', flexDirection: 'column', gap: '8px' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '6px', fontWeight: 700, fontSize: '12.5px', color: '#9333ea' }}>
                  <PauseCircle size={14} /> Heldback Record Entry
                </div>
                {heldbackList.length > 0 && (
                  <span style={{ fontSize: '11px', fontWeight: 700, padding: '2px 7px', borderRadius: '10px', background: 'rgba(147, 51, 234, 0.14)', color: '#9333ea' }}>
                    {heldbackList.length} loaded
                  </span>
                )}
              </div>
              <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                {heldbackFileNames.length > 0
                  ? `Files: ${heldbackFileNames.join(', ')}`
                  : 'Tracks term-level or paper heldbacks (marks intact still simulate).'}
              </div>
              <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', padding: '4px 10px', borderRadius: '6px', background: '#9333ea', color: 'white', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}>
                  <Upload size={12} /> {heldbackList.length > 0 ? 'Replace' : 'Upload Heldback'}
                  <input type="file" multiple accept=".xlsx,.xls,.csv" onChange={handleHeldbackExcelUpload} style={{ display: 'none' }} />
                </label>
                <button
                  type="button"
                  onClick={handleDownloadHeldbackTemplate}
                  style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '4px 9px', borderRadius: '6px', border: '1px solid rgba(147, 51, 234, 0.35)', background: 'transparent', color: '#9333ea', fontSize: '11.5px', fontWeight: 600, cursor: 'pointer' }}
                >
                  <Download size={12} /> Template
                </button>
                {heldbackList.length > 0 && (
                  <button
                    type="button"
                    onClick={handleClearHeldbackData}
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

      {/* Simulation Dashboard with Tabs */}
      {courseSimulationData.length > 0 && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '14px' }}>
          {/* Primary Tabs: Course-Wise Simulation vs Student-Wise Simulation */}
          <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', borderBottom: '2px solid var(--line)', paddingBottom: '10px' }}>
            <button
              type="button"
              onClick={() => setActiveTab('course')}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '8px',
                padding: '9px 16px',
                borderRadius: '8px',
                border: activeTab === 'course' ? '1.5px solid #10b981' : '1px solid var(--line)',
                background: activeTab === 'course' ? '#10b981' : 'var(--panel)',
                color: activeTab === 'course' ? 'white' : 'var(--ink)',
                fontWeight: 700,
                fontSize: '13px',
                cursor: 'pointer'
              }}
            >
              <TrendingUp size={15} />
              <span>Course-Wise Simulation</span>
              <span style={{ fontSize: '11px', padding: '1px 7px', borderRadius: '10px', background: activeTab === 'course' ? 'rgba(255,255,255,0.22)' : 'var(--bg)' }}>
                {courseSimulationData.length} courses
              </span>
            </button>

            <button
              type="button"
              onClick={() => setActiveTab('student')}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '8px',
                padding: '9px 16px',
                borderRadius: '8px',
                border: activeTab === 'student' ? '1.5px solid #0ea5e9' : '1px solid var(--line)',
                background: activeTab === 'student' ? '#0ea5e9' : 'var(--panel)',
                color: activeTab === 'student' ? 'white' : 'var(--ink)',
                fontWeight: 700,
                fontSize: '13px',
                cursor: 'pointer'
              }}
            >
              <Users size={15} />
              <span>Student-Wise Simulation</span>
              <span style={{ fontSize: '11px', padding: '1px 7px', borderRadius: '10px', background: activeTab === 'student' ? 'rgba(255,255,255,0.22)' : 'var(--bg)' }}>
                {totalUniqueStudents} students · {records.length} papers
              </span>
            </button>
          </div>

          {activeTab === 'student' ? (
            <StudentWiseSimulationPanel
              records={records}
              allowPrOnlyModeration={allowPrOnlyModeration}
              compareLevelA={compareLevelA}
              setCompareLevelA={setCompareLevelA}
              compareLevelB={compareLevelB}
              setCompareLevelB={setCompareLevelB}
              onFilteredDataChange={handleStudentFilteredChange}
            />
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: '14px' }}>
          {/* Filter Controls */}
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px', background: 'var(--panel)', padding: '12px 14px', borderRadius: '8px', border: '1px solid var(--line)' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
              <div style={{ position: 'relative', width: '260px' }}>
                <Search size={14} style={{ position: 'absolute', left: '9px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                <input
                  type="text"
                  placeholder="Filter courses, code, faculty..."
                  value={simSearchQuery}
                  onChange={(e) => setSimSearchQuery(e.target.value)}
                  style={{ width: '100%', padding: '6px 28px 6px 28px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)' }}
                />
                {simSearchQuery && (
                  <X
                    size={13}
                    onClick={() => setSimSearchQuery('')}
                    style={{ position: 'absolute', right: '8px', top: '50%', transform: 'translateY(-50%)', cursor: 'pointer', color: 'var(--muted)' }}
                  />
                )}
              </div>

              {distinctPrograms.length > 1 && (
                <select
                  value={programFilter}
                  onChange={(e) => setProgramFilter(e.target.value)}
                  style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', maxWidth: '320px' }}
                >
                  <option value="ALL">All Programs ({distinctPrograms.length})</option>
                  {distinctPrograms.map((p) => (
                    <option key={p} value={p}>{p}</option>
                  ))}
                </select>
              )}
            </div>

            <div style={{ fontSize: '11.5px', color: 'var(--muted)', fontWeight: 600 }}>
              Showing {filteredSimulationCourses.length} of {courseSimulationData.length} courses
            </div>
          </div>

          {/* Official University Statistics PDF Report Controls */}
          <div style={{ background: 'var(--panel)', border: '1px solid var(--line)', borderRadius: '8px', padding: '12px 14px', display: 'flex', flexDirection: 'column', gap: '12px' }}>
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '12px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                <FileText size={16} color="#6366f1" />
                <div>
                  <div style={{ fontSize: '12.5px', fontWeight: 700, color: 'var(--ink)' }}>
                    Kannur University Official Course Statistics Report (.pdf)
                  </div>
                  <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                    Generates bordered Examination Branch report with +1 to +10 pass counts, ESE/Total Min marks, Absent &amp; Malpractice ({exportCourseSource.length} course{exportCourseSource.length === 1 ? '' : 's'}).
                  </div>
                </div>
              </div>

              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                <input
                  type="text"
                  aria-label="Statistics report exam heading"
                  placeholder={inferredExamTitle}
                  value={reportExamTitle}
                  onChange={(e) => setReportExamTitle(e.target.value)}
                  style={{ width: '260px', padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)' }}
                />
                <select
                  aria-label="PDF report layout"
                  value={reportLayout}
                  onChange={(e) => setReportLayout(e.target.value)}
                  style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)' }}
                >
                  <option value="per-course">1 Course per Page (Official)</option>
                  <option value="compact">Compact Multi-Course Table</option>
                </select>
                <button
                  type="button"
                  onClick={handleExportOfficialCoursePdf}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    fontSize: '12px',
                    padding: '7px 13px',
                    background: '#6366f1',
                    color: 'white',
                    border: 'none',
                    borderRadius: '6px',
                    fontWeight: 700,
                    cursor: 'pointer'
                  }}
                >
                  <FileText size={13} /> Download Course PDF
                </button>
              </div>
            </div>

            <div style={{ borderTop: '1px dashed var(--line)', paddingTop: '10px', display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '12px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                <Layers size={16} color="#0d9488" />
                <div>
                  <div style={{ fontSize: '12.5px', fontWeight: 700, color: 'var(--ink)' }}>
                    Subject-Wise Statistics Report (.pdf)
                  </div>
                  <div style={{ fontSize: '11px', color: 'var(--muted)' }}>
                    Filter &amp; export PDFs grouped by course code subject stem (e.g. KU5DSC<strong>AAM</strong>301 → AAM - Aviation and Airport Management). {subjectGroups.length} subject{subjectGroups.length === 1 ? '' : 's'} detected.
                  </div>
                </div>
              </div>

              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                <select
                  aria-label="Select subject for PDF report"
                  value={activeSubjectCode}
                  onChange={(e) => setSelectedSubject(e.target.value)}
                  style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', maxWidth: '300px' }}
                >
                  <option value="ALL">All Subjects — Grouped ({subjectGroups.length} subjects)</option>
                  {subjectGroups.map((g) => (
                    <option key={g.subjectCode} value={g.subjectCode}>
                      {g.displayLabel} ({g.courses.length})
                    </option>
                  ))}
                </select>
                <select
                  aria-label="Subject PDF report layout"
                  value={subjectPdfLayout}
                  onChange={(e) => setSubjectPdfLayout(e.target.value)}
                  style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)' }}
                >
                  <option value="compact">Grouped Subject Table</option>
                  <option value="per-course">1 Course per Page</option>
                </select>
                <button
                  type="button"
                  onClick={handleExportSubjectPdf}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    fontSize: '12px',
                    padding: '7px 13px',
                    background: '#0d9488',
                    color: 'white',
                    border: 'none',
                    borderRadius: '6px',
                    fontWeight: 700,
                    cursor: 'pointer'
                  }}
                >
                  <Download size={13} /> Download Subject PDF
                </button>
                {subjectGroups.length > 1 && (
                  <button
                    type="button"
                    onClick={handleExportAllSubjectsZip}
                    style={{
                      display: 'inline-flex',
                      alignItems: 'center',
                      gap: '6px',
                      fontSize: '12px',
                      padding: '7px 12px',
                      background: 'transparent',
                      color: '#0f766e',
                      border: '1px solid #0d9488',
                      borderRadius: '6px',
                      fontWeight: 700,
                      cursor: 'pointer'
                    }}
                  >
                    <Download size={13} /> All Subjects (.zip)
                  </button>
                )}
              </div>
            </div>
          </div>

          {/* Dual Pass Condition Verification Banner */}
          <div style={{ background: 'rgba(59, 130, 246, 0.08)', border: '1px solid rgba(59, 130, 246, 0.25)', borderRadius: '8px', padding: '10px 14px', display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '10px', fontSize: '11.5px' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
              <Sparkles size={16} color="#3b82f6" />
              <div>
                <strong style={{ color: 'var(--ink)' }}>Dual Pass Conditions Enforced for All Simulation Levels (+0 to +10):</strong>
                <span style={{ color: 'var(--muted)', marginLeft: '6px' }}>
                  1. <strong>30% ESE Rule</strong> (<code>ESE Overall + Mod ≥ ESE Min</code>) &nbsp;|&nbsp;
                  2. <strong>35% Overall Rule</strong> (<code>Course Overall + Mod ≥ Overall Min</code>) &nbsp;→&nbsp;
                  <span style={{ color: '#10b981', fontWeight: 700 }}>Pass awarded ONLY if BOTH rules pass.</span>
                </span>
              </div>
            </div>
            <div style={{ fontSize: '11px', color: 'var(--muted)', background: 'var(--bg)', padding: '3px 8px', borderRadius: '4px', border: '1px solid var(--line)' }}>
              Eligibility: {allowPrOnlyModeration ? 'Applied to TH & PR-Only' : 'Restricted to ESE-TH courses (Default)'}
            </div>
          </div>

          {/* KPI Summary Cards */}
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))', gap: '10px' }}>
            <div style={{ background: 'var(--panel)', padding: '10px 12px', borderRadius: '8px', border: '1px solid var(--line)' }}>
              <div style={{ fontSize: '10.5px', color: 'var(--muted)', fontWeight: 600 }}>Total Courses</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: 'var(--ink)', marginTop: '2px' }}>{simTotals.totalCourses}</div>
              <div style={{ fontSize: '10.5px', color: 'var(--muted)' }}>{simTotals.totalStudents} student entries</div>
            </div>

            <div style={{ background: 'rgba(239, 68, 68, 0.08)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(239, 68, 68, 0.25)' }}>
              <div style={{ fontSize: '10.5px', color: '#ef4444', fontWeight: 600 }}>Absentees (Ab)</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#ef4444', marginTop: '2px' }}>{simTotals.totalAbsent}</div>
              <div style={{ fontSize: '10.5px', color: '#ef4444' }}>Excluded from pass</div>
            </div>

            <div style={{ background: 'rgba(249, 115, 22, 0.08)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(249, 115, 22, 0.25)' }}>
              <div style={{ fontSize: '10.5px', color: '#f97316', fontWeight: 600 }}>Malpractice (MP)</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#f97316', marginTop: '2px' }}>{simTotals.totalMalpractice}</div>
              <div style={{ fontSize: '10.5px', color: '#f97316' }}>Excluded from pass</div>
            </div>

            <div style={{ background: 'rgba(147, 51, 234, 0.08)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(147, 51, 234, 0.25)' }}>
              <div style={{ fontSize: '10.5px', color: '#9333ea', fontWeight: 600 }}>Heldback / Held</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#9333ea', marginTop: '2px' }}>{simTotals.totalHeldback}</div>
              <div style={{ fontSize: '10.5px', color: '#9333ea' }}>{simTotals.totalHeldMissing} missing comp.</div>
            </div>

            <div style={{ background: 'var(--panel)', padding: '10px 12px', borderRadius: '8px', border: '1px solid var(--line)' }}>
              <div style={{ fontSize: '10.5px', color: 'var(--muted)', fontWeight: 600 }}>30% ESE Pass (0 Mod)</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#6366f1', marginTop: '2px' }}>{simTotals.rawEsePass}</div>
              <div style={{ fontSize: '10.5px', color: '#6366f1', fontWeight: 600 }}>{simTotals.rawEsePassPct}% meet ESE ≥ 30%</div>
            </div>

            <div style={{ background: 'var(--panel)', padding: '10px 12px', borderRadius: '8px', border: '1px solid var(--line)' }}>
              <div style={{ fontSize: '10.5px', color: 'var(--muted)', fontWeight: 600 }}>35% Overall Pass (0 Mod)</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#8b5cf6', marginTop: '2px' }}>{simTotals.rawOverallPass}</div>
              <div style={{ fontSize: '10.5px', color: '#8b5cf6', fontWeight: 600 }}>{simTotals.rawOverallPassPct}% meet Agg ≥ 35%</div>
            </div>

            <div style={{ background: 'rgba(59, 130, 246, 0.08)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(59, 130, 246, 0.25)' }}>
              <div style={{ fontSize: '10.5px', color: '#3b82f6', fontWeight: 600 }}>Normal Pass (Both Met)</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#3b82f6', marginTop: '2px' }}>{simTotals.rawPass}</div>
              <div style={{ fontSize: '10.5px', color: '#3b82f6', fontWeight: 600 }}>{simTotals.rawPassPct}% raw combined pass</div>
            </div>

            <div style={{ background: 'rgba(245, 158, 11, 0.1)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(245, 158, 11, 0.3)' }}>
              <div style={{ fontSize: '10.5px', color: '#d97706', fontWeight: 600 }}>Pass at +5 Mod</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#d97706', marginTop: '2px' }}>{simTotals.modPass[5]}</div>
              <div style={{ fontSize: '10.5px', color: '#d97706', fontWeight: 600 }}>{simTotals.modPassPct(5)}% (+{simTotals.rescuedAtMod(5)})</div>
            </div>

            <div style={{ background: 'rgba(16, 185, 129, 0.12)', padding: '10px 12px', borderRadius: '8px', border: '1px solid rgba(16, 185, 129, 0.35)' }}>
              <div style={{ fontSize: '10.5px', color: '#10b981', fontWeight: 600 }}>Pass at +10 Mod</div>
              <div style={{ fontSize: '17px', fontWeight: 700, color: '#10b981', marginTop: '2px' }}>{simTotals.modPass[10]}</div>
              <div style={{ fontSize: '10.5px', color: '#10b981', fontWeight: 600 }}>{simTotals.modPassPct(10)}% (+{simTotals.rescuedAtMod(10)})</div>
            </div>
          </div>

          {/* Simulation Table Container */}
          <div style={{ overflow: 'auto', maxHeight: '62vh', border: '1px solid var(--line)', borderRadius: '8px', background: 'var(--panel)' }}>
            <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px' }}>
              <thead style={{ position: 'sticky', top: 0, background: 'var(--bg)', zIndex: 10, borderBottom: '2px solid var(--line)' }}>
                <tr>
                  <th style={{ padding: '10px 12px', textAlign: 'left', color: 'var(--muted)', fontWeight: 600, width: '110px' }}>Course Code</th>
                  <th style={{ padding: '10px 12px', textAlign: 'left', color: 'var(--muted)', fontWeight: 600, minWidth: '160px' }}>Course Name</th>
                  <th style={{ padding: '10px 12px', textAlign: 'center', color: 'var(--muted)', fontWeight: 600, width: '90px' }}>Type</th>
                  <th style={{ padding: '10px 12px', textAlign: 'center', color: 'var(--muted)', fontWeight: 600, width: '65px' }}>Total</th>
                  <th style={{ padding: '10px 8px', textAlign: 'center', color: '#ef4444', fontWeight: 600, width: '65px', background: 'rgba(239, 68, 68, 0.05)' }}>Absent</th>
                  <th style={{ padding: '10px 8px', textAlign: 'center', color: '#f97316', fontWeight: 600, width: '65px', background: 'rgba(249, 115, 22, 0.05)' }}>MP</th>
                  <th style={{ padding: '10px 8px', textAlign: 'center', color: '#9333ea', fontWeight: 600, width: '75px', background: 'rgba(147, 51, 234, 0.05)' }}>Heldback</th>
                  <th style={{ padding: '10px 8px', textAlign: 'center', color: '#6366f1', fontWeight: 600, width: '75px', background: 'rgba(99, 102, 241, 0.05)' }}>30% ESE</th>
                  <th style={{ padding: '10px 8px', textAlign: 'center', color: '#8b5cf6', fontWeight: 600, width: '75px', background: 'rgba(139, 92, 246, 0.05)' }}>35% Agg</th>
                  <th style={{ padding: '10px 10px', textAlign: 'center', color: 'var(--ink)', fontWeight: 700, width: '95px', background: 'rgba(59, 130, 246, 0.1)' }}>Normal (Both)</th>
                  {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map((m) => (
                    <th
                      key={m}
                      style={{
                        padding: '10px 6px',
                        textAlign: 'center',
                        color: m === 5 ? '#d97706' : m === 10 ? '#10b981' : 'var(--muted)',
                        fontWeight: m === 5 || m === 10 ? 700 : 600,
                        width: '50px',
                        background: m === 5 ? 'rgba(245, 158, 11, 0.1)' : m === 10 ? 'rgba(16, 185, 129, 0.1)' : 'transparent'
                      }}
                    >
                      +{m}
                    </th>
                  ))}
                  <th style={{ padding: '10px 12px', textAlign: 'center', color: '#10b981', fontWeight: 700, width: '95px', background: 'rgba(16, 185, 129, 0.08)' }}>Max Gain (+10)</th>
                </tr>
              </thead>
              <tbody>
                {filteredSimulationCourses.length === 0 ? (
                  <tr>
                    <td colSpan={21} style={{ padding: '32px', textAlign: 'center', color: 'var(--muted)' }}>
                      No matching courses found.
                    </td>
                  </tr>
                ) : (
                  filteredSimulationCourses.map((c, idx) => {
                    const rawPct = c.totalStudents > 0 ? ((c.rawPassCount / c.totalStudents) * 100).toFixed(0) : '0';
                    const maxRescued = c.passCountAtMod[10] - c.rawPassCount;
                    const plus10Pct = c.totalStudents > 0 ? ((c.passCountAtMod[10] / c.totalStudents) * 100).toFixed(0) : '0';

                    return (
                      <tr key={c.normCode} style={{ borderBottom: '1px solid var(--line)', background: idx % 2 === 0 ? 'transparent' : 'rgba(255, 255, 255, 0.02)' }}>
                        <td style={{ padding: '8px 12px', fontWeight: 600, color: 'var(--ink)' }}>{c.courseCode}</td>
                        <td style={{ padding: '8px 12px', color: 'var(--muted)' }}>
                          <div style={{ fontWeight: 500, color: 'var(--ink)' }}>{c.courseName}</div>
                          {c.program && <div style={{ fontSize: '10.5px', color: 'var(--muted)' }}>{c.program}</div>}
                        </td>
                        <td style={{ padding: '8px 12px', textAlign: 'center' }}>
                          {c.hasEseTh && c.hasEsePr ? (
                            <span style={{ fontSize: '10.5px', padding: '2px 6px', borderRadius: '4px', background: 'rgba(59, 130, 246, 0.12)', color: '#3b82f6', fontWeight: 600 }}>
                              TH + PR
                            </span>
                          ) : c.isPrOnly ? (
                            <span
                              style={{
                                fontSize: '10.5px',
                                padding: '2px 6px',
                                borderRadius: '4px',
                                background: allowPrOnlyModeration ? 'rgba(16, 185, 129, 0.12)' : 'rgba(239, 68, 68, 0.12)',
                                color: allowPrOnlyModeration ? '#10b981' : '#ef4444',
                                fontWeight: 600
                              }}
                            >
                              PR-Only {allowPrOnlyModeration ? '✓' : '✗'}
                            </span>
                          ) : (
                            <span style={{ fontSize: '10.5px', padding: '2px 6px', borderRadius: '4px', background: 'rgba(99, 102, 241, 0.12)', color: '#6366f1', fontWeight: 600 }}>
                              Theory (TH)
                            </span>
                          )}
                        </td>
                        <td style={{ padding: '8px 12px', textAlign: 'center', fontWeight: 600 }}>
                          {c.totalStudents}
                          {c.heldCount > 0 && (
                            <div style={{ fontSize: '9.5px', color: '#9333ea', fontWeight: 600 }}>
                              {c.heldCount} held
                            </div>
                          )}
                        </td>
                        <td style={{ padding: '8px 8px', textAlign: 'center', color: (c.absentCount || 0) > 0 ? '#ef4444' : 'var(--muted)', fontWeight: (c.absentCount || 0) > 0 ? 600 : 400, background: 'rgba(239, 68, 68, 0.03)' }}>
                          {c.absentCount || 0}
                        </td>
                        <td style={{ padding: '8px 8px', textAlign: 'center', color: (c.malpracticeCount || 0) > 0 ? '#f97316' : 'var(--muted)', fontWeight: (c.malpracticeCount || 0) > 0 ? 600 : 400, background: 'rgba(249, 115, 22, 0.03)' }}>
                          {c.malpracticeCount || 0}
                        </td>
                        <td style={{ padding: '8px 8px', textAlign: 'center', color: (c.heldbackCount || 0) > 0 ? '#9333ea' : 'var(--muted)', fontWeight: (c.heldbackCount || 0) > 0 ? 600 : 400, background: 'rgba(147, 51, 234, 0.03)' }}>
                          {c.heldbackCount || 0}
                        </td>
                        <td style={{ padding: '8px 8px', textAlign: 'center', color: '#6366f1', background: 'rgba(99, 102, 241, 0.03)' }}>
                          {c.rawEsePassCount}
                        </td>
                        <td style={{ padding: '8px 8px', textAlign: 'center', color: '#8b5cf6', background: 'rgba(139, 92, 246, 0.03)' }}>
                          {c.rawOverallPassCount}
                        </td>
                        <td style={{ padding: '8px 10px', textAlign: 'center', background: 'rgba(59, 130, 246, 0.06)' }}>
                          <span style={{ fontWeight: 700, color: 'var(--ink)' }}>{c.rawPassCount}</span>
                          <span style={{ fontSize: '10.5px', color: 'var(--muted)', marginLeft: '3px' }}>({rawPct}%)</span>
                        </td>
                        {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map((m) => {
                          const cnt = c.passCountAtMod[m];
                          const diff = cnt - c.rawPassCount;
                          const isHighlight = m === 5 || m === 10;
                          return (
                            <td
                              key={m}
                              style={{
                                padding: '8px 5px',
                                textAlign: 'center',
                                fontWeight: diff > 0 ? 600 : 400,
                                color: diff > 0 ? (m === 10 ? '#10b981' : m >= 5 ? '#d97706' : 'var(--ink)') : 'var(--muted)',
                                background: isHighlight ? (m === 10 ? 'rgba(16, 185, 129, 0.05)' : 'rgba(245, 158, 11, 0.05)') : 'transparent'
                              }}
                            >
                              {cnt}
                              {diff > 0 && (
                                <div style={{ fontSize: '9.5px', color: m === 10 ? '#10b981' : '#f59e0b', fontWeight: 700 }}>
                                  +{diff}
                                </div>
                              )}
                            </td>
                          );
                        })}
                        <td style={{ padding: '8px 12px', textAlign: 'center', background: 'rgba(16, 185, 129, 0.05)' }}>
                          {maxRescued > 0 ? (
                            <span style={{ display: 'inline-flex', alignItems: 'center', gap: '2px', background: 'rgba(16, 185, 129, 0.15)', color: '#10b981', padding: '2px 6px', borderRadius: '10px', fontWeight: 700, fontSize: '11px' }}>
                              +{maxRescued} ({plus10Pct}%)
                            </span>
                          ) : (
                            <span style={{ color: 'var(--muted)', fontSize: '11px' }}>0</span>
                          )}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
              {filteredSimulationCourses.length > 0 && (
                <tfoot style={{ position: 'sticky', bottom: 0, background: 'var(--bg)', borderTop: '2px solid var(--line)', fontWeight: 700 }}>
                  <tr>
                    <td colSpan={3} style={{ padding: '10px 12px', color: 'var(--ink)' }}>TOTAL (All Filtered Courses)</td>
                    <td style={{ padding: '10px 12px', textAlign: 'center', color: 'var(--ink)' }}>{simTotals.totalStudents}</td>
                    <td style={{ padding: '10px 8px', textAlign: 'center', color: '#ef4444' }}>{simTotals.totalAbsent}</td>
                    <td style={{ padding: '10px 8px', textAlign: 'center', color: '#f97316' }}>{simTotals.totalMalpractice}</td>
                    <td style={{ padding: '10px 8px', textAlign: 'center', color: '#9333ea' }}>{simTotals.totalHeldback}</td>
                    <td style={{ padding: '10px 8px', textAlign: 'center', color: '#6366f1' }}>{simTotals.rawEsePass}</td>
                    <td style={{ padding: '10px 8px', textAlign: 'center', color: '#8b5cf6' }}>{simTotals.rawOverallPass}</td>
                    <td style={{ padding: '10px 10px', textAlign: 'center', color: '#3b82f6', background: 'rgba(59, 130, 246, 0.08)' }}>
                      {simTotals.rawPass} ({simTotals.rawPassPct}%)
                    </td>
                    {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map((m) => (
                      <td
                        key={m}
                        style={{
                          padding: '10px 5px',
                          textAlign: 'center',
                          color: m === 10 ? '#10b981' : m === 5 ? '#d97706' : 'var(--ink)',
                          background: m === 10 ? 'rgba(16, 185, 129, 0.1)' : m === 5 ? 'rgba(245, 158, 11, 0.1)' : 'transparent'
                        }}
                      >
                        {simTotals.modPass[m]}
                      </td>
                    ))}
                    <td style={{ padding: '10px 12px', textAlign: 'center', color: '#10b981', background: 'rgba(16, 185, 129, 0.1)' }}>
                      +{simTotals.rescuedAtMod(10)} ({simTotals.modPassPct(10)}%)
                    </td>
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
};

export default AdesPassSimulationPage;
