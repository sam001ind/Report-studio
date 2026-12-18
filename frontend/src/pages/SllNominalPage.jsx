import { useState, useMemo, useEffect } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import JSZip from 'jszip';
import { 
  Download, 
  UploadCloud, 
  FileSpreadsheet, 
  Archive, 
  FileText,
  Printer,
  Search, 
  BookOpen, 
  Users,
  Sliders,
  MapPin,
  RotateCcw,
  Sparkles,
  GraduationCap,
  Building2,
  RefreshCw
} from 'lucide-react';
import { readSpreadsheetFile } from '../utils/excelParser';
import { downloadGuidedExcelTemplate, EXCEL_IMPORT_TEMPLATES } from '../utils/excelTemplateBuilder';

const SAMPLE_NOMINAL_DATA = [
  { "Programme": "B.A. English (Private Registration)", "Venue_Code": "101", "Venue_Name": "Alpha Arts and Science College", "Seat_No": "1001", "Student_Name": "Student Alpha", "Course_Code": "ENG1B01", "Course_Title": "Reading Poetry", "Session": "FN" },
  { "Programme": "B.A. English (Private Registration)", "Venue_Code": "101", "Venue_Name": "Alpha Arts and Science College", "Seat_No": "1001", "Student_Name": "Student Alpha", "Course_Code": "ENG1A01", "Course_Title": "Communication Skills in English", "Session": "AN" },
  { "Programme": "B.A. English (Private Registration)", "Venue_Code": "101", "Venue_Name": "Alpha Arts and Science College", "Seat_No": "1002", "Student_Name": "Student Beta", "Course_Code": "ENG1B01", "Course_Title": "Reading Poetry", "Session": "FN" },
  { "Programme": "B.A. English (Private Registration)", "Venue_Code": "101", "Venue_Name": "Alpha Arts and Science College", "Seat_No": "1002", "Student_Name": "Student Beta", "Course_Code": "LNG1A07", "Course_Title": "Language and Literature", "Session": "AN" },
  { "Programme": "B.A. English (Private Registration)", "Venue_Code": "101", "Venue_Name": "Alpha Arts and Science College", "Seat_No": "1003", "Student_Name": "Student Gamma", "Course_Code": "ENG1B01", "Course_Title": "Reading Poetry", "Session": "FN" },
  { "Programme": "B.Sc. Computer Science", "Venue_Code": "102", "Venue_Name": "Beta Commerce and Science College", "Seat_No": "2001", "Student_Name": "Student Delta", "Course_Code": "BCS1B01", "Course_Title": "Computer Fundamentals & HTML", "Session": "FN" },
  { "Programme": "B.Sc. Computer Science", "Venue_Code": "102", "Venue_Name": "Beta Commerce and Science College", "Seat_No": "2001", "Student_Name": "Student Delta", "Course_Code": "MAT1C01", "Course_Title": "Mathematics I", "Session": "AN" },
  { "Programme": "B.Sc. Computer Science", "Venue_Code": "102", "Venue_Name": "Beta Commerce and Science College", "Seat_No": "2002", "Student_Name": "Student Epsilon", "Course_Code": "BCS1B01", "Course_Title": "Computer Fundamentals & HTML", "Session": "FN" },
  { "Programme": "B.Com Finance", "Venue_Code": "103", "Venue_Name": "Gamma Government College", "Seat_No": "3001", "Student_Name": "Student Zeta", "Course_Code": "BCM1B01", "Course_Title": "Management Concepts & Business Ethics", "Session": "FN" },
  { "Programme": "B.Com Finance", "Venue_Code": "103", "Venue_Name": "Gamma Government College", "Seat_No": "3002", "Student_Name": "Student Eta", "Course_Code": "BCM1B01", "Course_Title": "Management Concepts & Business Ethics", "Session": "FN" }
];

const SllNominalPage = () => {

  // Upload and file states
  const [headers, setHeaders] = useState([]);
  const [rawRows, setRawRows] = useState([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [statusMsg, setStatusMsg] = useState('Ready to upload Excel or ZIP files.');
  const [statusType, setStatusType] = useState('normal'); // 'normal' | 'error' | 'success'

  // Header & Title Configuration
  const [universityName, setUniversityName] = useState('Sample University');
  const [branchName, setBranchName] = useState('(Examination Branch)');
  const [examTitle, setExamTitle] = useState('Venue-Wise Candidate Nominal Roll & Attendance Record');
  const [sessionName, setSessionName] = useState('I Semester Degree Examination - November 2025');
  const [groupByOption, setGroupByOption] = useState('programme_venue'); // 'programme_venue' | 'venue'
  const [formatCodeDotNameDot, setFormatCodeDotNameDot] = useState(true); // 'CODE. - NAME.' toggle

  // Column mapping (0-indexed indices)
  const [columnMapping, setColumnMapping] = useState({
    programme: -1,
    venueCode: -1,
    venueName: -1,
    seatNo: -1,
    name: -1,
    courseCode: -1,
    courseTitle: -1,
    session: -1
  });

  // UI Navigation & Filters
  const [activeGroupKey, setActiveGroupKey] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  const [showConfig, setShowConfig] = useState(false);

  const setStatus = (msg, type = 'normal') => {
    setStatusMsg(msg);
    setStatusType(type);
  };

  // Auto-detect columns on headers update
  useEffect(() => {
    if (headers.length > 0) {
      const norm = headers.map(h => String(h || '').toLowerCase().replace(/[^a-z0-9]/g, ''));
      
      const findBest = (patterns) => {
        for (const pat of patterns) {
          if (typeof pat === 'string') {
            const idx = norm.findIndex(n => n === pat);
            if (idx !== -1) return idx;
          } else if (typeof pat === 'function') {
            const idx = norm.findIndex(pat);
            if (idx !== -1) return idx;
          }
        }
        return -1;
      };

      const autoMap = {
        // 1. Seat / Register Number (Prefer SeatNumber, RegisterNo, CandidateCode over PRN)
        seatNo: findBest([
          'seatnumber', 'seatno', 'registerno', 'registernumber', 'regno', 'candidatecode',
          n => n.includes('seat') && (n.includes('no') || n.includes('num')),
          n => n.includes('reg') && (n.includes('no') || n.includes('num')),
          'seat', 'rollno', 'rollnumber', 'prn', n => n.includes('prn')
        ]),

        // 2. Candidate Name (Avoid Father, Mother, Venue, College, Program, Paper, User, Vernacular names)
        name: findBest([
          'fullname', 'studentname', 'candidatename', 'nameofthecandidate', 'nameofthestudent', 'studentfullname',
          n => (n.includes('name') || n.includes('candidate') || n.includes('student')) && 
               !n.includes('father') && !n.includes('mother') && !n.includes('parent') && 
               !n.includes('venue') && !n.includes('college') && !n.includes('center') && !n.includes('centre') && 
               !n.includes('program') && !n.includes('course') && !n.includes('paper') && !n.includes('sub') && 
               !n.includes('event') && !n.includes('grp') && !n.includes('group') && !n.includes('vernacular') && 
               !n.includes('user') && !n.includes('regional'),
          'name'
        ]),

        // 3. Venue Code (Prefer VenueCode, ExamCenterCode over RegionalCenterCode)
        venueCode: findBest([
          'venuecode', 'examcentercode', 'centercode', 'collegecode',
          n => n.includes('venue') && n.includes('code') && !n.includes('preferred') && !n.includes('regional'),
          n => n.includes('center') && n.includes('code') && !n.includes('preferred') && !n.includes('regional'),
          n => n.includes('college') && n.includes('code') && !n.includes('regional'),
          n => n.includes('centercode') || n.includes('venuecode')
        ]),

        // 4. Venue Name (Prefer VenueName, ExamCenterName over RegionalCenterName)
        venueName: findBest([
          'venuename', 'examcentername', 'centername', 'collegename', 'studycentername',
          n => n.includes('venue') && (n.includes('name') || n.includes('title')) && !n.includes('preferred') && !n.includes('regional'),
          n => n.includes('center') && (n.includes('name') || n.includes('title')) && !n.includes('preferred') && !n.includes('regional'),
          n => (n.includes('college') || n.includes('studycenter')) && n.includes('name') && !n.includes('regional'),
          n => n.includes('venuename') || n.includes('centername')
        ]),

        // 5. Course Code (Prefer PaperCode, CourseCode, SubjectCode, QPCode)
        courseCode: findBest([
          'papercode', 'coursecode', 'subjectcode', 'qpcode',
          n => n.includes('paper') && n.includes('code'),
          n => n.includes('course') && n.includes('code'),
          n => n.includes('subject') && n.includes('code'),
          n => n.includes('qp') && n.includes('code')
        ]),

        // 6. Course Title (Prefer PaperName, CourseTitle, SubjectName, CourseName, PaperTitle)
        courseTitle: findBest([
          'papername', 'coursetitle', 'subjectname', 'coursename', 'papertitle',
          n => n.includes('paper') && (n.includes('name') || n.includes('title')),
          n => n.includes('course') && (n.includes('title') || n.includes('name')) && !n.includes('code'),
          n => n.includes('subject') && (n.includes('name') || n.includes('title')) && !n.includes('code'),
          'title'
        ]),

        // 7. Programme (Prefer Programme Name, Branch, ProgramFullName)
        programme: findBest([
          'programmename', 'programname', 'branch', 'programfullname', 'programmefullname',
          n => n.includes('program') && n.includes('name') && !n.includes('term') && !n.includes('part') && !n.includes('code') && !n.includes('abbr'),
          'programmecode', 'programcode',
          n => n.includes('programme') || n.includes('program')
        ]),

        // 8. Session (Prefer EventName, ProgramTerm, Session - NEVER dateofbirth)
        session: findBest([
          'eventname', 'programterm', 'examsession', 'session',
          n => n.includes('event') && n.includes('name'),
          n => n.includes('term') && !n.includes('code'),
          n => n.includes('session') && !n.includes('time'),
          n => (n.includes('exam') || n.includes('examination')) && n.includes('date')
        ])
      };

      setColumnMapping(autoMap);

      // Auto-detect Examination Session name from uploaded data if available
      if (rawRows.length > 0 && autoMap.session !== -1) {
        const sessHeader = headers[autoMap.session];
        const sampleSess = rawRows.find(r => r[sessHeader])?.[sessHeader];
        if (sampleSess && typeof sampleSess === 'string' && sampleSess.trim()) {
          setSessionName(sampleSess.trim());
        }
      }
    }
  }, [headers, rawRows]);

  // Load sample dataset
  const loadSampleData = () => {
    setIsProcessing(true);
    setStatus('Loading sample dataset...', 'normal');
    setTimeout(() => {
      const cols = Object.keys(SAMPLE_NOMINAL_DATA[0]);
      setHeaders(cols);
      setRawRows(SAMPLE_NOMINAL_DATA);
      setIsProcessing(false);
      setStatus(`Loaded ${SAMPLE_NOMINAL_DATA.length} sample nominal records.`, 'success');
    }, 150);
  };

  // Universal File Upload Handler (Auto-extracts .xlsx, .xls, .xlsm, .csv, .zip)
  const handleFileObject = async (file) => {
    if (!file) return;

    setIsProcessing(true);
    setStatus(`Reading file "${file.name}"...`, 'normal');

    try {
      const { rows, columns } = await readSpreadsheetFile(file);
      setHeaders(columns);
      setRawRows(rows);
      setActiveGroupKey('');
      setStatus(`Successfully loaded ${rows.length} rows from ${file.name}!`, 'success');
    } catch (err) {
      setStatus(`Error reading file: ${err.message}`, 'error');
    } finally {
      setIsProcessing(false);
    }
  };

  const handleFileUpload = (e) => {
    const file = e.target.files?.[0];
    if (file) handleFileObject(file);
  };

  // Reset tool state
  const handleReset = () => {
    setHeaders([]);
    setRawRows([]);
    setActiveGroupKey('');
    setSearchQuery('');
    setStatus('Ready to upload Excel or ZIP files.', 'normal');
  };

  // Process & Group Data by [Programme + Venue] or [Venue] with Multi-Subject Merging per Seat No
  const processedGroups = useMemo(() => {
    if (!rawRows.length || !headers.length) return {};

    const groups = {};

    rawRows.forEach((row) => {
      // Extract mapped values
      const getVal = (colIdx, fallback = '') => {
        if (colIdx === -1) return fallback;
        const key = headers[colIdx];
        if (!key) return fallback;
        const val = row[key];
        return val !== undefined && val !== null ? String(val).trim() : fallback;
      };

      const prog = getVal(columnMapping.programme, 'General Programme');
      const vCode = getVal(columnMapping.venueCode, '');
      const vName = getVal(columnMapping.venueName, 'Unassigned Venue');
      const seatNo = getVal(columnMapping.seatNo, 'N/A');
      const studentName = getVal(columnMapping.name, 'Candidate');
      const cCode = getVal(columnMapping.courseCode, '');
      const cTitle = getVal(columnMapping.courseTitle, '');
      const sess = getVal(columnMapping.session, '');

      // Venue Display Label
      const venueLabel = vCode ? `${vCode} - ${vName}` : vName;

      // Group Key Strategy
      const groupKey = groupByOption === 'programme_venue'
        ? `${prog} • ${venueLabel}`
        : venueLabel;

      if (!groups[groupKey]) {
        groups[groupKey] = {
          programme: prog,
          venueCode: vCode,
          venueName: vName,
          venueLabel,
          candidatesMap: {}
        };
      }

      // Group courses by Seat Number for this Candidate
      if (!groups[groupKey].candidatesMap[seatNo]) {
        groups[groupKey].candidatesMap[seatNo] = {
          seatNo,
          studentName,
          courses: []
        };
      }

      // Append course if not duplicate
      if (cCode || cTitle) {
        let cleanCode = String(cCode || '').trim().replace(/^[.\s]+|[.\s]+$/g, '');
        let cleanTitle = String(cTitle || '').trim().replace(/^[-–—:.\s]+|[.\s]+$/g, '');
        
        let formattedCode = cleanCode;
        let formattedTitle = cleanTitle;

        if (formatCodeDotNameDot) {
          // When ticked: ensure CODE. and NAME. have trailing periods
          if (formattedCode && !formattedCode.endsWith('.')) formattedCode += '.';
          if (formattedTitle && !formattedTitle.endsWith('.')) formattedTitle += '.';
        } else {
          // When unticked: omit all trailing periods from both CODE and NAME
          formattedCode = formattedCode.replace(/\.+$/g, '').trim();
          formattedTitle = formattedTitle.replace(/\.+$/g, '').trim();
        }

        const displayStr = formattedCode && formattedTitle 
          ? `${formattedCode} - ${formattedTitle}` 
          : (formattedCode || formattedTitle);

        const courseItem = {
          code: formattedCode,
          title: formattedTitle,
          session: sess,
          display: displayStr
        };
        const exists = groups[groupKey].candidatesMap[seatNo].courses.some(c => c.code === formattedCode && c.title === formattedTitle);
        if (!exists) {
          groups[groupKey].candidatesMap[seatNo].courses.push(courseItem);
        }
      }
    });

    // Convert candidatesMap to sorted candidate array
    const finalized = {};
    Object.entries(groups).forEach(([gKey, gData]) => {
      const candidateList = Object.values(gData.candidatesMap).sort((a, b) => {
        // Natural alphanumeric sort on Seat No
        return a.seatNo.localeCompare(b.seatNo, undefined, { numeric: true, sensitivity: 'base' });
      });

      finalized[gKey] = {
        ...gData,
        candidates: candidateList,
        totalCandidates: candidateList.length
      };
    });

    return finalized;
  }, [rawRows, headers, columnMapping, groupByOption, formatCodeDotNameDot]);

  const groupKeys = useMemo(() => Object.keys(processedGroups).sort(), [processedGroups]);
  const effectiveGroupKey = activeGroupKey && processedGroups[activeGroupKey] ? activeGroupKey : (groupKeys[0] || '');

  // Unique list of programmes for cascading selector
  const programmesList = useMemo(() => {
    const set = new Set();
    groupKeys.forEach(k => {
      if (processedGroups[k]?.programme) set.add(processedGroups[k].programme);
    });
    return Array.from(set).sort();
  }, [groupKeys, processedGroups]);

  const currentProgramme = processedGroups[effectiveGroupKey]?.programme || programmesList[0] || '';

  const venuesForCurrentProg = useMemo(() => {
    if (groupByOption !== 'programme_venue') return groupKeys;
    return groupKeys.filter(k => processedGroups[k]?.programme === currentProgramme);
  }, [groupByOption, groupKeys, processedGroups, currentProgramme]);

  // Statistics
  const stats = useMemo(() => {
    if (!groupKeys.length) return { totalGroups: 0, totalCandidates: 0, totalUniqueCourses: 0, totalVenues: 0 };
    
    let totalCands = 0;
    const courseSet = new Set();
    const venueSet = new Set();

    groupKeys.forEach(k => {
      const g = processedGroups[k];
      totalCands += g.totalCandidates;
      venueSet.add(g.venueLabel);
      g.candidates.forEach(c => {
        c.courses.forEach(crs => courseSet.add(crs.code || crs.title));
      });
    });

    return {
      totalGroups: groupKeys.length,
      totalCandidates: totalCands,
      totalUniqueCourses: courseSet.size,
      totalVenues: venueSet.size
    };
  }, [groupKeys, processedGroups]);

  // Filtered candidate list for active tab & search
  const currentTabCandidates = useMemo(() => {
    if (!effectiveGroupKey || !processedGroups[effectiveGroupKey]) return [];
    let list = processedGroups[effectiveGroupKey].candidates;

    if (searchQuery.trim()) {
      const q = searchQuery.toLowerCase();
      list = list.filter(c => 
        c.seatNo.toLowerCase().includes(q) ||
        c.studentName.toLowerCase().includes(q) ||
        c.courses.some(crs => crs.display.toLowerCase().includes(q))
      );
    }
    return list;
  }, [effectiveGroupKey, processedGroups, searchQuery]);

  // Core PDF Generator for a single Programme + Venue combination
  const generateGroupPdfDocument = (targetKey) => {
    if (!targetKey || !processedGroups[targetKey]) return null;

    const gData = processedGroups[targetKey];
    const doc = new jsPDF('p', 'mm', 'a4');

    // Header
    doc.setFontSize(14);
    doc.setFont('helvetica', 'bold');
    doc.text(universityName, 105, 14, { align: 'center' });

    doc.setFontSize(10.5);
    doc.setFont('helvetica', 'bold');
    doc.text(branchName, 105, 19.5, { align: 'center' });

    doc.setFontSize(10);
    doc.setFont('helvetica', 'bold');
    doc.text(examTitle, 105, 25, { align: 'center' });

    if (sessionName) {
      doc.setFontSize(9.5);
      doc.setFont('helvetica', 'normal');
      doc.text(sessionName, 105, 30, { align: 'center' });
    }

    // Venue & Programme Info Box (Stacked with auto-wrapping for long names)
    const progText = `Programme: ${gData.programme || 'N/A'}`;
    const venueText = `Venue: ${gData.venueLabel || 'N/A'}`;

    doc.setFontSize(9);
    doc.setFont('helvetica', 'bold');
    
    // Auto-wrap long lines so they never truncate or overflow
    const progLines = doc.splitTextToSize(progText, 172);
    const venueLines = doc.splitTextToSize(venueText, 172);
    
    const boxHeight = Math.max(13, (progLines.length + venueLines.length) * 4.2 + 4);

    doc.setDrawColor(180, 180, 180);
    doc.setFillColor(248, 249, 250);
    doc.roundedRect(14, 34, 182, boxHeight, 2, 2, 'FD');

    let textY = 38;
    doc.setTextColor(20, 20, 20);
    doc.text(progLines, 18, textY);
    textY += progLines.length * 4.2;
    
    doc.setTextColor(23, 107, 135);
    doc.text(venueLines, 18, textY);

    // Table Content with rowSpan for individual course divider lines
    const tableBody = [];
    gData.candidates.forEach((cand, candIdx) => {
      const cCount = Math.max(1, cand.courses.length);
      if (cand.courses.length === 0) {
        tableBody.push([
          { content: String(candIdx + 1), styles: { halign: 'center', valign: 'middle' } },
          { content: cand.seatNo, styles: { halign: 'center', valign: 'middle', fontStyle: 'bold' } },
          { content: cand.studentName, styles: { halign: 'left', valign: 'middle', fontStyle: 'bold' } },
          { content: '—', styles: { halign: 'left', valign: 'middle' } },
          { content: '', styles: { halign: 'center', valign: 'middle' } }
        ]);
      } else {
        cand.courses.forEach((crs, crsIdx) => {
          if (crsIdx === 0) {
            tableBody.push([
              { content: String(candIdx + 1), rowSpan: cCount, styles: { halign: 'center', valign: 'middle' } },
              { content: cand.seatNo, rowSpan: cCount, styles: { halign: 'center', valign: 'middle', fontStyle: 'bold' } },
              { content: cand.studentName, rowSpan: cCount, styles: { halign: 'left', valign: 'middle', fontStyle: 'bold' } },
              { content: crs.display, styles: { halign: 'left', valign: 'middle' } },
              { content: '', rowSpan: cCount, styles: { halign: 'center', valign: 'middle' } }
            ]);
          } else {
            tableBody.push([
              { content: crs.display, styles: { halign: 'left', valign: 'middle' } }
            ]);
          }
        });
      }
    });

    const startTableY = 34 + boxHeight + 4;

    autoTable(doc, {
      startY: startTableY,
      head: [['Sl No', 'Register Number', 'Candidate Name', 'Courses', 'Remarks']],
      body: tableBody,
      theme: 'grid',
      styles: { 
        font: 'helvetica',
        fontSize: 8, 
        valign: 'middle',
        cellPadding: { top: 1.5, bottom: 1.5, left: 2.5, right: 2.5 }, 
        minCellHeight: 5,
        textColor: [0, 0, 0],
        lineColor: [100, 100, 100],
        lineWidth: 0.18,
        overflow: 'linebreak'
      },
      headStyles: { 
        fillColor: [240, 240, 240], 
        textColor: [0, 0, 0], 
        fontSize: 8.5, 
        fontStyle: 'bold',
        halign: 'center',
        valign: 'middle',
        cellPadding: { top: 2.5, bottom: 2.5, left: 2, right: 2 },
        lineColor: [100, 100, 100],
        lineWidth: 0.18
      },
      columnStyles: {
        0: { cellWidth: 10, halign: 'center', valign: 'middle' },
        1: { cellWidth: 30, fontStyle: 'bold', halign: 'center', valign: 'middle' },
        2: { cellWidth: 42, fontStyle: 'bold', valign: 'middle' },
        3: { cellWidth: 76, valign: 'middle' },
        4: { cellWidth: 24, valign: 'middle' }
      },
      didDrawPage: (data) => {
        doc.setFontSize(8);
        doc.setTextColor(100);
        doc.text(`Page ${data.pageNumber} of ${doc.internal.getNumberOfPages()}`, 105, 290, { align: 'center' });
      }
    });

    return doc;
  };

  // EXPORT: Single Venue / Group PDF
  const exportSingleGroupPdf = (gKey) => {
    const targetKey = gKey || effectiveGroupKey;
    const gData = processedGroups[targetKey];
    if (!gData) return;

    const doc = generateGroupPdfDocument(targetKey);
    if (!doc) return;

    const sanitize = (str) => String(str || '').replace(/[/\\?%*:|"<>•]/g, '_').replace(/\s+/g, ' ').trim();
    const safeProg = sanitize(gData.programme).slice(0, 40);
    const safeVenue = sanitize(gData.venueLabel).slice(0, 40);

    doc.save(`Nominal_Roll_${safeProg}_${safeVenue}.pdf`);
  };

  // EXPORT: Consolidated Master PDF (All Venues Combined)
  const exportConsolidatedPdf = () => {
    if (!groupKeys.length) return;
    setStatus('Generating consolidated PDF for all venues...', 'normal');
    setIsProcessing(true);

    try {
      const doc = new jsPDF('p', 'mm', 'a4');

      groupKeys.forEach((gKey, gIdx) => {
        if (gIdx > 0) doc.addPage();

        const gData = processedGroups[gKey];

        doc.setFontSize(14);
        doc.setFont('helvetica', 'bold');
        doc.text(universityName, 105, 14, { align: 'center' });

        doc.setFontSize(10.5);
        doc.setFont('helvetica', 'bold');
        doc.text(branchName, 105, 19.5, { align: 'center' });

        doc.setFontSize(10);
        doc.setFont('helvetica', 'bold');
        doc.text(examTitle, 105, 25, { align: 'center' });

        if (sessionName) {
          doc.setFontSize(9.5);
          doc.setFont('helvetica', 'normal');
          doc.text(sessionName, 105, 30, { align: 'center' });
        }

        const progText = `Programme: ${gData.programme || 'N/A'}`;
        const venueText = `Venue: ${gData.venueLabel || 'N/A'}`;

        doc.setFontSize(9);
        doc.setFont('helvetica', 'bold');
        
        const progLines = doc.splitTextToSize(progText, 172);
        const venueLines = doc.splitTextToSize(venueText, 172);
        
        const boxHeight = Math.max(13, (progLines.length + venueLines.length) * 4.2 + 4);

        doc.setDrawColor(180, 180, 180);
        doc.setFillColor(248, 249, 250);
        doc.roundedRect(14, 34, 182, boxHeight, 2, 2, 'FD');

        let textY = 38;
        doc.setTextColor(20, 20, 20);
        doc.text(progLines, 18, textY);
        textY += progLines.length * 4.2;
        
        doc.setTextColor(23, 107, 135);
        doc.text(venueLines, 18, textY);

        const tableBody = [];
        gData.candidates.forEach((cand, candIdx) => {
          const cCount = Math.max(1, cand.courses.length);
          if (cand.courses.length === 0) {
            tableBody.push([
              { content: String(candIdx + 1), styles: { halign: 'center', valign: 'middle' } },
              { content: cand.seatNo, styles: { halign: 'center', valign: 'middle', fontStyle: 'bold' } },
              { content: cand.studentName, styles: { halign: 'left', valign: 'middle', fontStyle: 'bold' } },
              { content: '—', styles: { halign: 'left', valign: 'middle' } },
              { content: '', styles: { halign: 'center', valign: 'middle' } }
            ]);
          } else {
            cand.courses.forEach((crs, crsIdx) => {
              if (crsIdx === 0) {
                tableBody.push([
                  { content: String(candIdx + 1), rowSpan: cCount, styles: { halign: 'center', valign: 'middle' } },
                  { content: cand.seatNo, rowSpan: cCount, styles: { halign: 'center', valign: 'middle', fontStyle: 'bold' } },
                  { content: cand.studentName, rowSpan: cCount, styles: { halign: 'left', valign: 'middle', fontStyle: 'bold' } },
                  { content: crs.display, styles: { halign: 'left', valign: 'middle' } },
                  { content: '', rowSpan: cCount, styles: { halign: 'center', valign: 'middle' } }
                ]);
              } else {
                tableBody.push([
                  { content: crs.display, styles: { halign: 'left', valign: 'middle' } }
                ]);
              }
            });
          }
        });

        const startTableY = 34 + boxHeight + 4;

        autoTable(doc, {
          startY: startTableY,
          head: [['Sl No', 'Register Number', 'Candidate Name', 'Courses', 'Remarks']],
          body: tableBody,
          theme: 'grid',
          styles: { 
            font: 'helvetica',
            fontSize: 8, 
            valign: 'middle',
            cellPadding: { top: 1.5, bottom: 1.5, left: 2.5, right: 2.5 }, 
            minCellHeight: 5,
            textColor: [0, 0, 0],
            lineColor: [100, 100, 100],
            lineWidth: 0.18,
            overflow: 'linebreak'
          },
          headStyles: { 
            fillColor: [240, 240, 240], 
            textColor: [0, 0, 0], 
            fontSize: 8.5, 
            fontStyle: 'bold',
            halign: 'center',
            valign: 'middle',
            cellPadding: { top: 2.5, bottom: 2.5, left: 2, right: 2 },
            lineColor: [100, 100, 100],
            lineWidth: 0.18
          },
          columnStyles: {
            0: { cellWidth: 10, halign: 'center', valign: 'middle' },
            1: { cellWidth: 30, fontStyle: 'bold', halign: 'center', valign: 'middle' },
            2: { cellWidth: 42, fontStyle: 'bold', valign: 'middle' },
            3: { cellWidth: 76, valign: 'middle' },
            4: { cellWidth: 24, valign: 'middle' }
          }
        });
      });

      doc.save('Master_Consolidated_Nominal_Roll.pdf');
      setStatus('Consolidated Master PDF downloaded successfully!', 'success');
    } catch (err) {
      setStatus(`Error generating consolidated PDF: ${err.message}`, 'error');
    } finally {
      setIsProcessing(false);
    }
  };

  // EXPORT: All Individual Programme + Venue PDFs as a ZIP Archive
  const exportIndividualPdfsZip = async () => {
    if (!groupKeys.length) return;
    setStatus('Generating individual PDFs for all Programme + Venue combinations...', 'normal');
    setIsProcessing(true);

    try {
      const zip = new JSZip();
      const sanitize = (str) => String(str || '').replace(/[/\\?%*:|"<>•]/g, '_').replace(/\s+/g, ' ').trim();

      groupKeys.forEach((gKey) => {
        const gData = processedGroups[gKey];
        const doc = generateGroupPdfDocument(gKey);
        if (!doc) return;

        const safeProg = sanitize(gData.programme || 'General_Programme').slice(0, 60);
        const safeVenue = sanitize(gData.venueLabel || 'Venue').slice(0, 60);
        const pdfBlob = doc.output('blob');

        if (groupByOption === 'programme_venue') {
          zip.file(`Individual_PDFs/${safeProg}/${safeVenue}_Nominal_Roll.pdf`, pdfBlob);
        } else {
          zip.file(`Individual_PDFs/${safeVenue}_Nominal_Roll.pdf`, pdfBlob);
        }
      });

      const zipBlob = await zip.generateAsync({ type: 'blob' });
      const url = URL.createObjectURL(zipBlob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Programme_Venue_Individual_PDFs.zip';
      a.click();
      URL.revokeObjectURL(url);

      setStatus(`Successfully exported ${groupKeys.length} individual Programme + Venue PDFs as a ZIP archive!`, 'success');
    } catch (err) {
      setStatus(`Error generating individual PDFs ZIP: ${err.message}`, 'error');
    } finally {
      setIsProcessing(false);
    }
  };

  // EXPORT: All Groups & Complete Report in ZIP Archive (Individual PDFs, Consolidated Master PDF & Excel)
  const exportAllGroupsZip = async () => {
    if (!groupKeys.length) return;
    setStatus('Generating complete ZIP package with all venue nominal rolls...', 'normal');
    setIsProcessing(true);

    try {
      const zip = new JSZip();
      const sanitize = (str) => String(str || '').replace(/[/\\?%*:|"<>•]/g, '_').replace(/\s+/g, ' ').trim();
      const consolidatedDoc = new jsPDF('p', 'mm', 'a4');

      groupKeys.forEach((gKey, gIdx) => {
        const gData = processedGroups[gKey];
        const doc = generateGroupPdfDocument(gKey);

        if (gIdx > 0) consolidatedDoc.addPage();

        // Build consolidated page
        consolidatedDoc.setFontSize(14);
        consolidatedDoc.setFont('helvetica', 'bold');
        consolidatedDoc.text(universityName, 105, 14, { align: 'center' });

        consolidatedDoc.setFontSize(10.5);
        consolidatedDoc.setFont('helvetica', 'bold');
        consolidatedDoc.text(branchName, 105, 19.5, { align: 'center' });

        consolidatedDoc.setFontSize(10);
        consolidatedDoc.setFont('helvetica', 'bold');
        consolidatedDoc.text(examTitle, 105, 25, { align: 'center' });

        if (sessionName) {
          consolidatedDoc.setFontSize(9.5);
          consolidatedDoc.setFont('helvetica', 'normal');
          consolidatedDoc.text(sessionName, 105, 30, { align: 'center' });
        }

        const progText = `Programme: ${gData.programme || 'N/A'}`;
        const venueText = `Venue: ${gData.venueLabel || 'N/A'}`;

        consolidatedDoc.setFontSize(9);
        consolidatedDoc.setFont('helvetica', 'bold');
        
        const progLines = consolidatedDoc.splitTextToSize(progText, 172);
        const venueLines = consolidatedDoc.splitTextToSize(venueText, 172);
        
        const boxHeight = Math.max(13, (progLines.length + venueLines.length) * 4.2 + 4);

        consolidatedDoc.setDrawColor(180, 180, 180);
        consolidatedDoc.setFillColor(248, 249, 250);
        consolidatedDoc.roundedRect(14, 34, 182, boxHeight, 2, 2, 'FD');

        let textY = 38;
        consolidatedDoc.setTextColor(20, 20, 20);
        consolidatedDoc.text(progLines, 18, textY);
        textY += progLines.length * 4.2;
        
        consolidatedDoc.setTextColor(23, 107, 135);
        consolidatedDoc.text(venueLines, 18, textY);

        const tableBody = [];
        gData.candidates.forEach((cand, candIdx) => {
          const cCount = Math.max(1, cand.courses.length);
          if (cand.courses.length === 0) {
            tableBody.push([
              { content: String(candIdx + 1), styles: { halign: 'center', valign: 'middle' } },
              { content: cand.seatNo, styles: { halign: 'center', valign: 'middle', fontStyle: 'bold' } },
              { content: cand.studentName, styles: { halign: 'left', valign: 'middle', fontStyle: 'bold' } },
              { content: '—', styles: { halign: 'left', valign: 'middle' } },
              { content: '', styles: { halign: 'center', valign: 'middle' } }
            ]);
          } else {
            cand.courses.forEach((crs, crsIdx) => {
              if (crsIdx === 0) {
                tableBody.push([
                  { content: String(candIdx + 1), rowSpan: cCount, styles: { halign: 'center', valign: 'middle' } },
                  { content: cand.seatNo, rowSpan: cCount, styles: { halign: 'center', valign: 'middle', fontStyle: 'bold' } },
                  { content: cand.studentName, rowSpan: cCount, styles: { halign: 'left', valign: 'middle', fontStyle: 'bold' } },
                  { content: crs.display, styles: { halign: 'left', valign: 'middle' } },
                  { content: '', rowSpan: cCount, styles: { halign: 'center', valign: 'middle' } }
                ]);
              } else {
                tableBody.push([
                  { content: crs.display, styles: { halign: 'left', valign: 'middle' } }
                ]);
              }
            });
          }
        });

        const startTableY = 34 + boxHeight + 4;

        autoTable(consolidatedDoc, {
          startY: startTableY,
          head: [['Sl No', 'Register Number', 'Candidate Name', 'Courses', 'Remarks']],
          body: tableBody,
          theme: 'grid',
          styles: { 
            font: 'helvetica',
            fontSize: 8, 
            valign: 'middle',
            cellPadding: { top: 1.5, bottom: 1.5, left: 2.5, right: 2.5 }, 
            minCellHeight: 5,
            textColor: [0, 0, 0],
            lineColor: [100, 100, 100],
            lineWidth: 0.18,
            overflow: 'linebreak'
          },
          headStyles: { 
            fillColor: [240, 240, 240], 
            textColor: [0, 0, 0], 
            fontSize: 8.5, 
            fontStyle: 'bold',
            halign: 'center',
            valign: 'middle',
            cellPadding: { top: 2.5, bottom: 2.5, left: 2, right: 2 },
            lineColor: [100, 100, 100],
            lineWidth: 0.18
          },
          columnStyles: {
            0: { cellWidth: 10, halign: 'center', valign: 'middle' },
            1: { cellWidth: 30, fontStyle: 'bold', halign: 'center', valign: 'middle' },
            2: { cellWidth: 42, fontStyle: 'bold', valign: 'middle' },
            3: { cellWidth: 76, valign: 'middle' },
            4: { cellWidth: 24, valign: 'middle' }
          }
        });

        // Add individual PDF into ZIP with clean folder hierarchy
        if (doc) {
          const safeProg = sanitize(gData.programme || 'General_Programme').slice(0, 60);
          const safeVenue = sanitize(gData.venueLabel || 'Venue').slice(0, 60);
          const pdfBlob = doc.output('blob');

          if (groupByOption === 'programme_venue') {
            zip.file(`Individual_PDFs/${safeProg}/${safeVenue}_Nominal_Roll.pdf`, pdfBlob);
          } else {
            zip.file(`Individual_PDFs/${safeVenue}_Nominal_Roll.pdf`, pdfBlob);
          }
        }
      });

      // Add Master Consolidated PDF to ZIP
      const consolidatedPdfBlob = consolidatedDoc.output('blob');
      zip.file('Master_Consolidated_Nominal_Roll.pdf', consolidatedPdfBlob);

      // Add Master Excel to ZIP
      const wb = XLSX.utils.book_new();
      const summaryRows = [
        ['VENUE-WISE NOMINAL ROLL MASTER SUMMARY'],
        ['Generated At', new Date().toLocaleString()],
        ['Total Venues', stats.totalVenues],
        ['Total Groups', stats.totalGroups],
        ['Total Candidates', stats.totalCandidates],
        ['Total Unique Courses', stats.totalUniqueCourses],
        [''],
        ['SL NO', 'PROGRAMME', 'VENUE', 'CANDIDATE COUNT']
      ];
      groupKeys.forEach((gKey, idx) => {
        const g = processedGroups[gKey];
        summaryRows.push([idx + 1, g.programme, g.venueLabel, g.totalCandidates]);
      });
      const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
      XLSX.utils.book_append_sheet(wb, wsSummary, 'Summary');

      groupKeys.forEach((gKey, gIdx) => {
        const g = processedGroups[gKey];
        const rowsData = g.candidates.map((c, cIdx) => ({
          'Sl_No': cIdx + 1,
          'Register_Number': c.seatNo,
          'Candidate_Name': c.studentName,
          'Courses': c.courses.map(crs => crs.display).join('; '),
          'Remarks': '',
          'Programme': g.programme,
          'Venue': g.venueLabel
        }));
        const ws = XLSX.utils.json_to_sheet(rowsData);
        const sheetName = `Group_${gIdx + 1}_${g.venueCode || 'V'}`.slice(0, 30);
        XLSX.utils.book_append_sheet(wb, ws, sheetName);
      });
      const excelBuffer = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      zip.file('Master_Venue_Nominal_Roll.xlsx', excelBuffer);

      const zipBlob = await zip.generateAsync({ type: 'blob' });
      const url = URL.createObjectURL(zipBlob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Venue_Nominal_Roll_Complete_Report.zip';
      a.click();
      URL.revokeObjectURL(url);

      setStatus(`Exported Complete Report ZIP with ${groupKeys.length} individual venue PDFs, Consolidated PDF, and Master Excel!`, 'success');
    } catch (err) {
      setStatus(`Error generating ZIP: ${err.message}`, 'error');
    } finally {
      setIsProcessing(false);
    }
  };

  // EXPORT: Master Multi-Sheet Excel Workbook
  const exportMasterExcel = () => {
    if (!groupKeys.length) return;
    const wb = XLSX.utils.book_new();

    // Summary Sheet
    const summaryRows = [
      ['VENUE-WISE NOMINAL ROLL MASTER SUMMARY'],
      ['Generated At', new Date().toLocaleString()],
      ['Total Venues', stats.totalVenues],
      ['Total Groups', stats.totalGroups],
      ['Total Candidates', stats.totalCandidates],
      ['Total Unique Courses', stats.totalUniqueCourses],
      [''],
      ['SL NO', 'PROGRAMME', 'VENUE', 'CANDIDATE COUNT']
    ];

    groupKeys.forEach((gKey, idx) => {
      const g = processedGroups[gKey];
      summaryRows.push([idx + 1, g.programme, g.venueLabel, g.totalCandidates]);
    });

    const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
    XLSX.utils.book_append_sheet(wb, wsSummary, 'Summary');

    // Tab per Venue / Group
    groupKeys.forEach((gKey, gIdx) => {
      const g = processedGroups[gKey];
      const rowsData = g.candidates.map((c, cIdx) => ({
        'Sl_No': cIdx + 1,
        'Register_Number': c.seatNo,
        'Candidate_Name': c.studentName,
        'Courses': c.courses.map(crs => crs.display).join('; '),
        'Remarks': '',
        'Programme': g.programme,
        'Venue': g.venueLabel
      }));

      const ws = XLSX.utils.json_to_sheet(rowsData);
      const sheetName = `Group_${gIdx + 1}_${g.venueCode || 'V'}`.slice(0, 30);
      XLSX.utils.book_append_sheet(wb, ws, sheetName);
    });

    XLSX.writeFile(wb, 'Master_Venue_Nominal_Roll.xlsx');
    setStatus('Master Excel downloaded successfully!', 'success');
  };

  return (
    <div style={{ maxWidth: '1440px', margin: '0 auto', padding: '24px 20px 80px', fontFamily: 'var(--font-family)' }}>
      
      {/* Top Navbar & Actions Header */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px', flexWrap: 'wrap', gap: '16px' }}>
        <div>
          <Link to="/" style={{ textDecoration: 'none', color: 'var(--accent)', fontWeight: 600, display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '13.5px', marginBottom: '6px' }}>
            ← Back to Portal
          </Link>
          <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
            <div style={{ background: 'var(--accent)', color: 'white', padding: '10px', borderRadius: '10px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
              <Building2 size={24} />
            </div>
            <div>
              <h1 style={{ margin: 0, fontSize: '24px', fontWeight: 800 }}>Venue-Wise Nominal Roll</h1>
              <p style={{ margin: '4px 0 0 0', color: 'var(--muted)', fontSize: '13.5px' }}>
                Compile nominal roll lists grouped by unique combinations of Programme + Venue with multi-subject merging.
              </p>
            </div>
          </div>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
          {groupKeys.length > 0 && (
            <>
              <button
                className="button"
                onClick={exportAllGroupsZip}
                disabled={isProcessing}
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '13px', padding: '9px 16px' }}
              >
                <Archive size={15} /> Download Complete Report (.zip)
              </button>

              <button
                className="button secondary"
                onClick={exportIndividualPdfsZip}
                disabled={isProcessing}
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '13px', padding: '9px 16px' }}
              >
                <Archive size={15} /> Individual PDFs (.zip)
              </button>

              <button
                className="button secondary"
                onClick={exportConsolidatedPdf}
                disabled={isProcessing}
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '13px', padding: '9px 16px' }}
              >
                <FileText size={15} /> Consolidated Master PDF
              </button>

              <button
                className="button secondary"
                onClick={exportMasterExcel}
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '13px', padding: '9px 16px' }}
              >
                <FileSpreadsheet size={15} /> Master Excel (.xlsx)
              </button>

              <button
                className="button secondary"
                onClick={() => setShowConfig(!showConfig)}
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '13px', padding: '9px 14px' }}
              >
                <Sliders size={15} /> {showConfig ? 'Hide Settings' : 'Settings'}
              </button>

              <button
                className="button secondary"
                onClick={handleReset}
                title="Clear and Upload New File"
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '13px', padding: '9px 14px' }}
              >
                <RotateCcw size={15} /> Reset
              </button>
            </>
          )}

          <span style={{ 
            fontSize: '12px', 
            fontWeight: 600, 
            padding: '5px 12px', 
            borderRadius: '20px', 
            background: statusType === 'success' ? 'rgba(16,185,129,0.12)' : statusType === 'error' ? 'rgba(239,68,68,0.12)' : 'var(--panel)',
            color: statusType === 'success' ? '#059669' : statusType === 'error' ? 'var(--danger)' : 'var(--muted)',
            border: '1px solid var(--line)'
          }}>
            {statusMsg}
          </span>
        </div>
      </div>

      {/* Upload Zone (Shown When No Data Loaded or in Settings) */}
      {groupKeys.length === 0 && (
        <div className="card" style={{ padding: '36px', marginBottom: '24px' }}>
          <div 
            onDragOver={(e) => { e.preventDefault(); e.stopPropagation(); }}
            onDrop={(e) => {
              e.preventDefault();
              e.stopPropagation();
              const file = e.dataTransfer.files?.[0];
              if (file) handleFileObject(file);
            }}
            style={{ border: '2px dashed var(--line)', borderRadius: '12px', padding: '40px 20px', textAlign: 'center', background: 'var(--bg)' }}
          >
            <UploadCloud size={44} color="var(--accent)" style={{ margin: '0 auto 12px', opacity: 0.8 }} />
            <div style={{ fontWeight: 800, fontSize: '17px', marginBottom: '6px' }}>
              Upload Nominal Roll Spreadsheet (.xlsx, .xls, .csv, .zip)
            </div>
            <p style={{ color: 'var(--muted)', fontSize: '13.5px', maxWidth: '640px', margin: '0 auto 20px', lineHeight: '1.5' }}>
              Drag and drop or select your <strong>.xlsx</strong> / <strong>.xls</strong> / <strong>.csv</strong> spreadsheet or a <strong>.zip</strong> archive. Supports all standard single-sheet and multi-sheet university examination exports.
            </p>
            
            <div style={{ display: 'flex', justifyContent: 'center', alignItems: 'center', gap: '14px', flexWrap: 'wrap' }}>
              <label className="button" style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', cursor: isProcessing ? 'wait' : 'pointer', padding: '11px 24px', fontSize: '14px', fontWeight: 700 }}>
                {isProcessing ? <RefreshCw size={16} className="spin" /> : <UploadCloud size={16} />}
                {isProcessing ? 'Reading & Extracting...' : 'Select .xlsx / Excel / ZIP File'}
                <input 
                  type="file" 
                  accept=".xlsx, .xls, .xlsm, .csv, .tsv, .zip, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/vnd.ms-excel, text/csv, application/zip" 
                  onChange={handleFileUpload} 
                  disabled={isProcessing} 
                  style={{ display: 'none' }} 
                />
              </label>

              <button 
                type="button"
                onClick={loadSampleData}
                disabled={isProcessing}
                className="button secondary"
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', padding: '11px 20px', fontSize: '14px' }}
              >
                <Sparkles size={16} /> Load Sample Dataset
              </button>

              <button
                type="button"
                onClick={() => downloadGuidedExcelTemplate(EXCEL_IMPORT_TEMPLATES.sllNominal)}
                className="button secondary"
                title="Download guided SLL Nominal Roll template with 3 sample rows and Instructions_Guide"
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', padding: '11px 18px', fontSize: '14px' }}
              >
                <FileSpreadsheet size={16} color="var(--accent)" /> Template (.xlsx)
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Collapsible Settings & Column Header Mappings Card */}
      {(showConfig || (headers.length > 0 && groupKeys.length === 0)) && (
        <div className="card" style={{ padding: '28px', marginBottom: '24px', background: 'var(--panel)', border: '1.5px solid var(--accent)' }}>
          <h3 style={{ margin: '0 0 16px 0', fontSize: '17px', color: 'var(--accent)', display: 'flex', alignItems: 'center', gap: '8px' }}>
            <Sliders size={18} /> Header Configurations & Column Header Mappings
          </h3>

          {/* Section 1: Title Customization */}
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '14px', marginBottom: '22px', paddingBottom: '20px', borderBottom: '1px solid var(--line)' }}>
            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '4px' }}>University Name:</label>
              <input type="text" value={universityName} onChange={(e) => setUniversityName(e.target.value)} style={{ width: '100%', fontSize: '13px' }} />
            </div>
            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '4px' }}>Branch / Department:</label>
              <input type="text" value={branchName} onChange={(e) => setBranchName(e.target.value)} style={{ width: '100%', fontSize: '13px' }} />
            </div>
            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '4px' }}>Examination Title:</label>
              <input type="text" value={examTitle} onChange={(e) => setExamTitle(e.target.value)} style={{ width: '100%', fontSize: '13px' }} />
            </div>
            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '4px' }}>Session / Month Year:</label>
              <input type="text" value={sessionName} onChange={(e) => setSessionName(e.target.value)} style={{ width: '100%', fontSize: '13px' }} />
            </div>
          </div>

          {/* Section 2: Column Dropdown Mappings */}
          <div style={{ fontSize: '13.5px', fontWeight: 700, marginBottom: '12px', color: 'var(--ink)' }}>
            Map Excel Columns to Nominal Roll Fields:
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '14px' }}>
            
            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '4px' }}>Programme Column (A)</label>
              <select value={columnMapping.programme} onChange={(e) => setColumnMapping({ ...columnMapping, programme: parseInt(e.target.value, 10) })} style={{ width: '100%', fontSize: '13px' }}>
                <option value="-1">-- Auto / Unspecified --</option>
                {headers.map((h, i) => <option key={i} value={i}>{h} (Col {i + 1})</option>)}
              </select>
            </div>

            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '4px' }}>Venue Code Column</label>
              <select value={columnMapping.venueCode} onChange={(e) => setColumnMapping({ ...columnMapping, venueCode: parseInt(e.target.value, 10) })} style={{ width: '100%', fontSize: '13px' }}>
                <option value="-1">-- Auto / Unspecified --</option>
                {headers.map((h, i) => <option key={i} value={i}>{h} (Col {i + 1})</option>)}
              </select>
            </div>

            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '4px' }}>Venue Name Column</label>
              <select value={columnMapping.venueName} onChange={(e) => setColumnMapping({ ...columnMapping, venueName: parseInt(e.target.value, 10) })} style={{ width: '100%', fontSize: '13px' }}>
                <option value="-1">-- Auto / Unspecified --</option>
                {headers.map((h, i) => <option key={i} value={i}>{h} (Col {i + 1})</option>)}
              </select>
            </div>

            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '4px' }}>Register Number Column</label>
              <select value={columnMapping.seatNo} onChange={(e) => setColumnMapping({ ...columnMapping, seatNo: parseInt(e.target.value, 10) })} style={{ width: '100%', fontSize: '13px' }}>
                <option value="-1">-- Auto / Unspecified --</option>
                {headers.map((h, i) => <option key={i} value={i}>{h} (Col {i + 1})</option>)}
              </select>
            </div>

            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '4px' }}>Candidate Name Column</label>
              <select value={columnMapping.name} onChange={(e) => setColumnMapping({ ...columnMapping, name: parseInt(e.target.value, 10) })} style={{ width: '100%', fontSize: '13px' }}>
                <option value="-1">-- Auto / Unspecified --</option>
                {headers.map((h, i) => <option key={i} value={i}>{h} (Col {i + 1})</option>)}
              </select>
            </div>

            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '4px' }}>Course Code Column</label>
              <select value={columnMapping.courseCode} onChange={(e) => setColumnMapping({ ...columnMapping, courseCode: parseInt(e.target.value, 10) })} style={{ width: '100%', fontSize: '13px' }}>
                <option value="-1">-- Auto / Unspecified --</option>
                {headers.map((h, i) => <option key={i} value={i}>{h} (Col {i + 1})</option>)}
              </select>
            </div>

            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '4px' }}>Course Title Column</label>
              <select value={columnMapping.courseTitle} onChange={(e) => setColumnMapping({ ...columnMapping, courseTitle: parseInt(e.target.value, 10) })} style={{ width: '100%', fontSize: '13px' }}>
                <option value="-1">-- Auto / Unspecified --</option>
                {headers.map((h, i) => <option key={i} value={i}>{h} (Col {i + 1})</option>)}
              </select>
            </div>

            <div>
              <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '4px' }}>Group By Strategy</label>
              <select value={groupByOption} onChange={(e) => setGroupByOption(e.target.value)} style={{ width: '100%', fontSize: '13px' }}>
                <option value="programme_venue">Programme + Venue (Default)</option>
                <option value="venue">Venue Code & Name Only</option>
              </select>
            </div>

            <div style={{ display: 'flex', alignItems: 'flex-end', paddingBottom: '6px' }}>
              <label style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '13px', fontWeight: 600, color: 'var(--ink)' }}>
                <input
                  type="checkbox"
                  checked={formatCodeDotNameDot}
                  onChange={(e) => setFormatCodeDotNameDot(e.target.checked)}
                  style={{ width: '16px', height: '16px', accentColor: 'var(--accent)', cursor: 'pointer' }}
                />
                Format: CODE. - NAME.
              </label>
            </div>

          </div>
        </div>
      )}

      {/* Main Content Area (When Data Loaded) */}
      {groupKeys.length > 0 && (
        <div>
          
          {/* Executive KPI Summary Cards */}
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '16px', marginBottom: '24px' }}>
            <div className="card" style={{ padding: '16px 20px', margin: 0, display: 'flex', alignItems: 'center', gap: '14px' }}>
              <div style={{ background: 'var(--accent-soft)', padding: '12px', borderRadius: '10px', color: 'var(--accent)' }}>
                <MapPin size={24} />
              </div>
              <div>
                <div style={{ fontSize: '12px', color: 'var(--muted)', fontWeight: 600, textTransform: 'uppercase' }}>Total Venues</div>
                <div style={{ fontSize: '22px', fontWeight: 700, color: 'var(--ink)' }}>{stats.totalVenues}</div>
              </div>
            </div>

            <div className="card" style={{ padding: '16px 20px', margin: 0, display: 'flex', alignItems: 'center', gap: '14px' }}>
              <div style={{ background: 'rgba(23, 107, 135, 0.15)', padding: '12px', borderRadius: '10px', color: 'var(--accent)' }}>
                <GraduationCap size={24} />
              </div>
              <div>
                <div style={{ fontSize: '12px', color: 'var(--muted)', fontWeight: 600, textTransform: 'uppercase' }}>Total Groups</div>
                <div style={{ fontSize: '22px', fontWeight: 700, color: 'var(--ink)' }}>{stats.totalGroups}</div>
              </div>
            </div>

            <div className="card" style={{ padding: '16px 20px', margin: 0, display: 'flex', alignItems: 'center', gap: '14px' }}>
              <div style={{ background: 'rgba(16, 185, 129, 0.15)', padding: '12px', borderRadius: '10px', color: '#10b981' }}>
                <Users size={24} />
              </div>
              <div>
                <div style={{ fontSize: '12px', color: 'var(--muted)', fontWeight: 600, textTransform: 'uppercase' }}>Total Candidates</div>
                <div style={{ fontSize: '22px', fontWeight: 700, color: 'var(--ink)' }}>{stats.totalCandidates}</div>
              </div>
            </div>

            <div className="card" style={{ padding: '16px 20px', margin: 0, display: 'flex', alignItems: 'center', gap: '14px' }}>
              <div style={{ background: 'rgba(139, 92, 246, 0.15)', padding: '12px', borderRadius: '10px', color: '#8b5cf6' }}>
                <BookOpen size={24} />
              </div>
              <div>
                <div style={{ fontSize: '12px', color: 'var(--muted)', fontWeight: 600, textTransform: 'uppercase' }}>Unique Courses</div>
                <div style={{ fontSize: '22px', fontWeight: 700, color: 'var(--ink)' }}>{stats.totalUniqueCourses}</div>
              </div>
            </div>
          </div>

          {/* Venue & Programme Navigation Toolbar */}
          <div className="card" style={{ padding: '18px 24px', marginBottom: '20px', background: 'var(--panel)', border: '1px solid var(--line)', borderRadius: '10px' }}>
            
            {/* Top Row: Programme & Venue Selectors */}
            <div style={{ display: 'grid', gridTemplateColumns: groupByOption === 'programme_venue' && programmesList.length > 1 ? 'repeat(auto-fit, minmax(320px, 1fr))' : '1fr', gap: '16px', marginBottom: '14px' }}>
              
              {groupByOption === 'programme_venue' && programmesList.length > 1 && (
                <div>
                  <label style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '13px', fontWeight: 700, color: 'var(--ink)', marginBottom: '6px' }}>
                    <GraduationCap size={15} color="var(--accent)" /> 1. Select Programme ({programmesList.length}):
                  </label>
                  <select
                    value={currentProgramme}
                    onChange={(e) => {
                      const newProg = e.target.value;
                      const firstMatchingKey = groupKeys.find(k => processedGroups[k]?.programme === newProg);
                      if (firstMatchingKey) setActiveGroupKey(firstMatchingKey);
                    }}
                    style={{ width: '100%', padding: '9px 12px', fontSize: '13px', fontWeight: 600, borderRadius: '8px', border: '1.5px solid var(--line)', background: 'white' }}
                  >
                    {programmesList.map((prog, pIdx) => {
                      const vCount = groupKeys.filter(k => processedGroups[k]?.programme === prog).length;
                      return (
                        <option key={pIdx} value={prog}>
                          {prog} ({vCount} Venues)
                        </option>
                      );
                    })}
                  </select>
                </div>
              )}

              <div>
                <label style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '13px', fontWeight: 700, color: 'var(--ink)', marginBottom: '6px' }}>
                  <MapPin size={15} color="var(--accent)" /> {groupByOption === 'programme_venue' && programmesList.length > 1 ? '2. Select Examination Venue' : 'Select Examination Venue'} ({venuesForCurrentProg.length}):
                </label>
                <select
                  value={effectiveGroupKey}
                  onChange={(e) => setActiveGroupKey(e.target.value)}
                  style={{ width: '100%', padding: '9px 12px', fontSize: '13px', fontWeight: 600, borderRadius: '8px', border: '1.5px solid var(--accent)', background: 'white' }}
                >
                  {venuesForCurrentProg.map((gKey, vIdx) => {
                    const g = processedGroups[gKey];
                    return (
                      <option key={gKey} value={gKey}>
                        {vIdx + 1}. {g.venueLabel} ({g.totalCandidates} Candidates)
                      </option>
                    );
                  })}
                </select>
              </div>

            </div>

            {/* Bottom Row: Quick Actions, Search, Prev/Next & Download */}
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px', paddingTop: '12px', borderTop: '1px solid var(--line)' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '14px', flexWrap: 'wrap', flex: 1, minWidth: '280px' }}>
                <div style={{ position: 'relative', width: '100%', maxWidth: '300px' }}>
                  <Search size={15} style={{ position: 'absolute', left: '10px', top: '50%', transform: 'translateY(-50%)', color: 'var(--muted)' }} />
                  <input 
                    type="text"
                    placeholder="Search candidates, register no..."
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    style={{ paddingLeft: '32px', fontSize: '13px', width: '100%' }}
                  />
                </div>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: '7px', cursor: 'pointer', fontSize: '13px', fontWeight: 600, color: 'var(--ink)', userSelect: 'none', background: '#f8fafc', padding: '6px 12px', borderRadius: '6px', border: '1px solid #cbd5e1' }}>
                  <input
                    type="checkbox"
                    checked={formatCodeDotNameDot}
                    onChange={(e) => setFormatCodeDotNameDot(e.target.checked)}
                    style={{ width: '15px', height: '15px', accentColor: 'var(--accent)', cursor: 'pointer' }}
                  />
                  Format: CODE. - NAME.
                </label>
              </div>

              <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
                <span style={{ fontSize: '12.5px', color: 'var(--muted)', fontWeight: 600 }}>
                  Venue {groupKeys.indexOf(effectiveGroupKey) + 1} of {groupKeys.length}
                </span>

                <button
                  className="button secondary"
                  disabled={groupKeys.indexOf(effectiveGroupKey) <= 0}
                  onClick={() => {
                    const currIdx = groupKeys.indexOf(effectiveGroupKey);
                    if (currIdx > 0) setActiveGroupKey(groupKeys[currIdx - 1]);
                  }}
                  style={{ padding: '7px 12px', fontSize: '12.5px' }}
                >
                  ← Prev
                </button>
                <button
                  className="button secondary"
                  disabled={groupKeys.indexOf(effectiveGroupKey) >= groupKeys.length - 1}
                  onClick={() => {
                    const currIdx = groupKeys.indexOf(effectiveGroupKey);
                    if (currIdx < groupKeys.length - 1) setActiveGroupKey(groupKeys[currIdx + 1]);
                  }}
                  style={{ padding: '7px 12px', fontSize: '12.5px' }}
                >
                  Next →
                </button>

                <button
                  className="button secondary"
                  onClick={() => exportSingleGroupPdf(effectiveGroupKey)}
                  style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '13px', padding: '7px 14px' }}
                >
                  <Download size={15} /> Download Venue PDF
                </button>

                <button
                  className="button secondary"
                  onClick={exportIndividualPdfsZip}
                  disabled={isProcessing}
                  title="Download all Programme + Venue combinations as individual PDFs inside a ZIP"
                  style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '13px', padding: '7px 14px' }}
                >
                  <Archive size={15} /> Individual PDFs (.zip)
                </button>

                <button
                  className="button secondary"
                  onClick={() => window.print()}
                  title="Direct Print A4 from browser"
                  style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '13px', padding: '7px 14px' }}
                >
                  <Printer size={15} /> Print A4
                </button>

                <button
                  className="button"
                  onClick={exportAllGroupsZip}
                  disabled={isProcessing}
                  style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '13px', padding: '7px 16px' }}
                >
                  <Archive size={15} /> Download Complete Report (.zip)
                </button>
              </div>
            </div>

          </div>

          {/* Live Preview Paper Display (Matches PDF Layout 1:1) */}
          <div className="card print-container" style={{ padding: '36px 40px', background: 'white', border: '1px solid var(--line)', borderRadius: '8px', boxShadow: '0 4px 20px rgba(0,0,0,0.06)' }}>
            
            {/* Rendered Header inside Paper */}
            <div style={{ textAlign: 'center', marginBottom: '24px', borderBottom: '1px solid #eee', paddingBottom: '16px' }}>
              <div style={{ fontSize: '20px', fontWeight: 800, color: '#000', letterSpacing: '0.2px', marginBottom: '4px' }}>
                {universityName}
              </div>
              <div style={{ fontSize: '15px', fontWeight: 700, color: '#111', marginBottom: '6px' }}>
                {branchName}
              </div>
              <div style={{ fontSize: '14.5px', fontWeight: 700, color: '#111', marginBottom: '4px' }}>
                {examTitle}
              </div>
              {sessionName && (
                <div style={{ fontSize: '14px', fontWeight: 600, color: '#222', marginBottom: '6px' }}>
                  {sessionName}
                </div>
              )}
              
              {/* Separate and Stacked Programme & Venue Box */}
              <div style={{ margin: '14px auto 0', maxWidth: '850px', background: '#f8fafc', padding: '12px 18px', borderRadius: '8px', border: '1px solid #e2e8f0', textAlign: 'center' }}>
                <div style={{ fontSize: '13.5px', color: '#1e293b', marginBottom: '6px', lineHeight: '1.4' }}>
                  <span style={{ fontWeight: 800, color: '#0f172a', textTransform: 'uppercase', fontSize: '11px', letterSpacing: '0.5px', background: '#e2e8f0', padding: '2px 8px', borderRadius: '4px', marginRight: '8px' }}>
                    Programme
                  </span>
                  <strong>{processedGroups[effectiveGroupKey]?.programme || 'N/A'}</strong>
                </div>
                <div style={{ fontSize: '14px', color: '#0f172a', lineHeight: '1.4' }}>
                  <span style={{ fontWeight: 800, color: '#0f172a', textTransform: 'uppercase', fontSize: '11px', letterSpacing: '0.5px', background: '#e2e8f0', padding: '2px 8px', borderRadius: '4px', marginRight: '8px' }}>
                    Venue
                  </span>
                  <strong style={{ color: 'var(--accent)' }}>{processedGroups[effectiveGroupKey]?.venueLabel || 'N/A'}</strong>
                </div>
              </div>
            </div>

            {/* Rendered Nominal Roll Table */}
            <div style={{ overflowX: 'auto' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '13px', fontFamily: 'inherit', border: '1px solid #777' }}>
                <thead>
                  <tr style={{ background: '#f0f0f0', color: '#000' }}>
                    <th style={{ border: '1px solid #777', padding: '10px 6px', width: '55px', textAlign: 'center', fontWeight: 700, verticalAlign: 'middle' }}>Sl No</th>
                    <th style={{ border: '1px solid #777', padding: '10px 10px', width: '140px', textAlign: 'center', fontWeight: 700, verticalAlign: 'middle' }}>Register Number</th>
                    <th style={{ border: '1px solid #777', padding: '10px 12px', width: '200px', textAlign: 'left', fontWeight: 700, verticalAlign: 'middle' }}>Candidate Name</th>
                    <th style={{ border: '1px solid #777', padding: '10px 14px', textAlign: 'left', fontWeight: 700, verticalAlign: 'middle' }}>Courses</th>
                    <th style={{ border: '1px solid #777', padding: '10px 8px', width: '120px', textAlign: 'center', fontWeight: 700, verticalAlign: 'middle' }}>Remarks</th>
                  </tr>
                </thead>
                <tbody>
                  {currentTabCandidates.length > 0 ? (
                    currentTabCandidates.map((cand, candIdx) => {
                      const cCount = Math.max(1, cand.courses.length);
                      if (cand.courses.length === 0) {
                        return (
                          <tr key={cand.seatNo} style={{ background: '#fff' }}>
                            <td style={{ border: '1px solid #777', padding: '8px 6px', textAlign: 'center', fontWeight: 600, verticalAlign: 'middle' }}>{candIdx + 1}</td>
                            <td style={{ border: '1px solid #777', padding: '8px 10px', textAlign: 'center', fontWeight: 700, verticalAlign: 'middle', fontFamily: 'monospace', fontSize: '13.5px' }}>{cand.seatNo}</td>
                            <td style={{ border: '1px solid #777', padding: '8px 12px', fontWeight: 700, verticalAlign: 'middle', textTransform: 'uppercase' }}>{cand.studentName}</td>
                            <td style={{ border: '1px solid #777', padding: '8px 12px', verticalAlign: 'middle' }}>—</td>
                            <td style={{ border: '1px solid #777', padding: '8px 8px', verticalAlign: 'middle' }}></td>
                          </tr>
                        );
                      }
                      return cand.courses.map((crs, cIdx) => (
                        <tr key={`${cand.seatNo}-${cIdx}`} style={{ background: '#fff' }}>
                          {cIdx === 0 && (
                            <>
                              <td rowSpan={cCount} style={{ border: '1px solid #777', padding: '8px 6px', textAlign: 'center', fontWeight: 600, verticalAlign: 'middle', fontSize: '13px' }}>
                                {candIdx + 1}
                              </td>
                              <td rowSpan={cCount} style={{ border: '1px solid #777', padding: '8px 10px', textAlign: 'center', fontWeight: 700, verticalAlign: 'middle', fontFamily: 'monospace', fontSize: '13.5px' }}>
                                {cand.seatNo}
                              </td>
                              <td rowSpan={cCount} style={{ border: '1px solid #777', padding: '8px 12px', fontWeight: 700, verticalAlign: 'middle', textTransform: 'uppercase', fontSize: '13px' }}>
                                {cand.studentName}
                              </td>
                            </>
                          )}
                          <td style={{ border: '1px solid #777', padding: '8px 12px', verticalAlign: 'middle', fontSize: '12.5px', color: '#111' }}>
                            {crs.display}
                          </td>
                          {cIdx === 0 && (
                            <td rowSpan={cCount} style={{ border: '1px solid #777', padding: '8px 8px', verticalAlign: 'middle' }}>
                              {/* Blank Remarks */}
                            </td>
                          )}
                        </tr>
                      ));
                    })
                  ) : (
                    <tr>
                      <td colSpan={5} style={{ textAlign: 'center', padding: '30px', color: 'var(--muted)' }}>
                        No records matching query "{searchQuery}"
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            {/* Table Footer / Summary */}
            <div style={{ marginTop: '20px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '13px', color: 'var(--muted)' }}>
              <div>
                Showing <strong>{currentTabCandidates.length}</strong> candidate(s) for <strong>{effectiveGroupKey}</strong>
              </div>
              <div style={{ fontWeight: 700, color: 'var(--ink)' }}>
                Venue Total: {processedGroups[effectiveGroupKey]?.totalCandidates} Candidates
              </div>
            </div>

          </div>

        </div>
      )}

    </div>
  );
};

export default SllNominalPage;
