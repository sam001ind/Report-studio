import * as XLSX from 'xlsx';

const EXCEL_MAX_CELL_CHARS = 32000;

export const safeExcelText = (val) => {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number' || typeof val === 'boolean') return val;
  // eslint-disable-next-line no-control-regex
  const cleaned = String(val).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
  if (cleaned.length > EXCEL_MAX_CELL_CHARS) {
    return `${cleaned.slice(0, EXCEL_MAX_CELL_CHARS - 16)}... [truncated]`;
  }
  return cleaned;
};

export const forceTextCells = (ws, colIndices = [], startRow = 1) => {
  if (!ws || !ws['!ref'] || colIndices.length === 0) return;
  const range = XLSX.utils.decode_range(ws['!ref']);
  for (let r = startRow; r <= range.e.r; r++) {
    for (let i = 0; i < colIndices.length; i++) {
      const c = colIndices[i];
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      if (!cell || cell.v === undefined || cell.v === null || cell.v === '') continue;
      const str = String(cell.v);
      cell.t = 's';
      cell.z = '@';
      cell.v = str;
      cell.w = str;
    }
  }
};

const forceTextAtRowCols = (ws, rowIdx, colIndices = []) => {
  if (!ws) return;
  for (let i = 0; i < colIndices.length; i++) {
    const addr = XLSX.utils.encode_cell({ r: rowIdx, c: colIndices[i] });
    const cell = ws[addr];
    if (!cell || cell.v === undefined || cell.v === null || cell.v === '') continue;
    const str = String(cell.v);
    cell.t = 's';
    cell.z = '@';
    cell.v = str;
    cell.w = str;
  }
};

export const formatCompCellText = (c, obt, max, compKey) => {
  if (!c) return '-';
  if ((c.missingComponents || []).includes(compKey)) return 'Missing';
  if (c.isAbsent && (obt === 'Absent (Ab)' || (c.absentStatus && !max))) return 'Ab';
  if (c.isMalpractice && (obt === 'Malpractice (MP)' || c.malpracticeStatus)) return 'MP';
  const hasMax = max !== null && max !== undefined && max !== '' && max !== 0;
  const hasObt = obt !== null && obt !== undefined && obt !== '';
  if (!hasMax && !hasObt) return '-';
  const isCF = (c.carriedForwardComponents || []).includes(compKey);
  return `${hasObt ? String(obt) : '0'}${hasMax ? ` / ${max}` : ''}${isCF ? ' CF' : ''}`;
};

export const formatCeTotalCellText = (c) => {
  if (!c) return '-';
  const hasCeMissing = (c.missingComponents || []).some((m) => m.startsWith('CE'));
  if (c.isHeld && (c.ceOverall === 'Held' || hasCeMissing)) return 'Held';
  const hasMax = c.ceMax !== null && c.ceMax !== undefined && c.ceMax !== '' && c.ceMax !== 0;
  const hasObt = c.ceOverall !== null && c.ceOverall !== undefined && c.ceOverall !== '';
  if (!hasMax && !hasObt) return '-';
  const allCeCF = (c.carriedForwardComponents || []).some((comp) => comp.startsWith('CE'));
  return `${hasObt ? String(c.ceOverall) : '0'}${hasMax ? ` / ${c.ceMax}` : ''}${allCeCF ? ' CF' : ''}`;
};

export const formatEseMarksMinText = (c) => {
  if (!c) return '-';
  if (c.isHeld) return 'Held';
  if (c.isAbsent) return 'Absent (Ab)';
  if (c.eseOverall !== null && c.eseOverall !== undefined && c.eseOverall !== '') {
    return `${c.eseOverall} / ${c.eseMin ?? '-'}`;
  }
  return '-';
};

export const formatOverallMarksMinText = (c) => {
  if (!c) return '-';
  if (c.isHeld) {
    const missing = c.missingComponents?.length ? `: ${c.missingComponents.join(', ')}` : '';
    return `Held (Missing${missing})`;
  }
  if (c.courseOverall !== null && c.courseOverall !== undefined && c.courseOverall !== '') {
    return `${c.courseOverall} / ${c.overallMin ?? '-'}`;
  }
  return '-';
};

export const formatCourseResultText = (c) => {
  if (!c) return '-';
  if (c.isHeldback && c.isHeld) {
    const missing = c.missingComponents?.length ? `: ${c.missingComponents.join(', ')}` : '';
    return `Fail (Held - Missing${missing}) (Heldback)`;
  }
  if (c.isHeldback) {
    if (c.rawPass) return 'Pass (Heldback)';
    if (c.isModeratedPass) return `Pass (Mod +${c.modMarks || 0}) (Heldback)`;
    return 'Fail (Heldback)';
  }
  if (c.isHeld) {
    const missing = c.missingComponents?.length ? `: ${c.missingComponents.join(', ')}` : '';
    return `Fail (Held - Missing${missing})`;
  }
  if (c.isMalpractice) return 'Fail (MP)';
  if (c.isAbsent) return 'Fail (Absent)';
  if (c.isModeratedPass) return 'Pass (Mod)';
  if (c.coursePass === 'Pass') return 'Pass';
  return 'Fail';
};

export const formatGazetteStatusText = (c) => {
  const ga = c?.gazetteAssurance;
  if (!ga) return '-';
  if (ga.isVerifiedReappear) return `Verified Reappear (${ga.matchingTerm || 'Gazette'})`;
  if (ga.isPriorPass) return `Improvement (${ga.matchingTerm || 'Prior Pass'})`;
  return 'Unlisted in Gazette Reappears';
};

export const formatAttemptLabel = (c) =>
  (c?.isImprovement || c?.attemptType === 'IMPROVEMENT') ? 'Improvement' : 'Supplementary';

export const formatSemesterResultText = (st, isGazetteUploaded = false) => {
  if (!st || !isGazetteUploaded) return '—';
  const heldbackSuffix = st.isHeldback ? ' (Heldback)' : '';
  if (st.isHeld) {
    const missing = st.missingComponents?.length ? `: ${st.missingComponents.join(', ')}` : '';
    return `Fail (Held - Missing${missing})${heldbackSuffix}`;
  }
  if (st.pendingGazetteBacklogs && st.pendingGazetteBacklogs.length > 0) {
    const bCount = st.pendingGazetteBacklogs.length;
    const extraFail = !st.isHeldback && st.finalFailedCourses > 0 ? `, ${st.finalFailedCourses} failed` : '';
    return `Fail (${bCount} Pending Backlog${bCount > 1 ? 's' : ''}${extraFail})${heldbackSuffix}`;
  }
  if (st.isRescuedSemester) return `Pass (Rescued)${heldbackSuffix}`;
  if (st.finalSemesterPass) return `Pass${heldbackSuffix}`;
  if (!st.isHeldback && st.absentCourses > 0) {
    const remFail = st.finalFailedCourses > st.absentCourses
      ? `, ${st.finalFailedCourses - st.absentCourses} failed`
      : '';
    return `Fail (${st.absentCourses} Absent${remFail})`;
  }
  return `Fail (${st.finalFailedCourses || 0} Failed)${heldbackSuffix}`;
};

const formatAttemptedSummary = (st) => {
  const parts = [];
  if (st.improvementCourses > 0) parts.push(`${st.improvementCourses} Imp`);
  if (st.supplementaryCourses > 0) parts.push(`${st.supplementaryCourses} Supp`);
  return `${st.totalCourses || 0} Papers${parts.length > 0 ? ` (${parts.join(', ')})` : ''}`;
};

const formatModTotalLabel = (st) => {
  const total = st.totalModerationMarks || 0;
  if (total <= 0) return 0;
  if (st.regularModerationMarks > 0) {
    return `+${total} Marks (Event: +${st.eventModerationMarks || 0} | Reg: +${st.regularModerationMarks})`;
  }
  return `+${total} Marks`;
};

const formatBreakdownTitle = (st) => {
  const coursesCount = (st.courses || []).length;
  const parts = [];
  if (st.improvementCourses > 0) parts.push(`${st.improvementCourses} Improvement`);
  if (st.supplementaryCourses > 0) parts.push(`${st.supplementaryCourses} Supplementary`);
  return `COURSE-BY-COURSE BREAKDOWN FOR ${st.seatNumber || st.prn} (${coursesCount} Attempted Papers${parts.length > 0 ? `: ${parts.join(', ')}` : ''})`;
};

export const buildStudentBreakdownWorkbook = (
  studentsToExport = [],
  { isGazetteUploaded = false, activeFilters = {} } = {}
) => {
  const students = Array.isArray(studentsToExport) ? studentsToExport : [];
  const wb = XLSX.utils.book_new();

  // Compute dynamic KPI totals across the exported subset
  let totalAttempted = 0;
  let totalImpPapers = 0;
  let totalSuppPapers = 0;
  let totalPassed = 0;
  let totalFailed = 0;
  let totalRawPass = 0;
  let totalFinalPass = 0;
  let totalRescued = 0;
  let totalHeld = 0;
  let totalHeldback = 0;

  for (let i = 0; i < students.length; i++) {
    const st = students[i];
    totalAttempted += st.totalCourses || 0;
    totalImpPapers += st.improvementCourses || 0;
    totalSuppPapers += st.supplementaryCourses || 0;
    totalPassed += st.finalPassedCourses || 0;
    totalFailed += st.finalFailedCourses || 0;
    if (st.isHeldback) totalHeldback += 1;
    if (st.isHeld) totalHeld += 1;
    if (st.rawSemesterPass) totalRawPass += 1;
    if (st.finalSemesterPass) totalFinalPass += 1;
    if (st.isRescuedSemester) totalRescued += 1;
  }

  const expCount = students.length;
  const avgPapers = expCount > 0 ? (totalAttempted / expCount).toFixed(1) : '0.0';
  const failedStudents = Math.max(0, expCount - totalFinalPass - totalHeld);
  const filterParts = [];
  if (activeFilters.search && String(activeFilters.search).trim()) {
    filterParts.push(`Search: "${String(activeFilters.search).trim()}"`);
  }
  if (activeFilters.college && activeFilters.college !== 'ALL') {
    filterParts.push(`College: ${activeFilters.college}`);
  }
  if (activeFilters.program && activeFilters.program !== 'ALL') {
    filterParts.push(`Program: ${activeFilters.program}`);
  }
  if (activeFilters.course && activeFilters.course !== 'ALL') {
    filterParts.push(`Course: ${activeFilters.course}`);
  }
  if (activeFilters.status && activeFilters.status !== 'ALL') {
    filterParts.push(`Status: ${activeFilters.status}`);
  }
  const activeFilterLine = filterParts.length > 0 ? filterParts.join(' | ') : 'All Records (No Active Filters)';

  // ---------------------------------------------------------------------------
  // Sheet 1: Complete_Breakdown_View (Visual mirror of the expanded UI screen)
  // ---------------------------------------------------------------------------
  const viewAoa = [
    [safeExcelText('ADES Supplementary / Improvement — Complete Student & Course Breakdown')],
    ['Generated On', new Date().toLocaleString()],
    ['Active Filters', safeExcelText(activeFilterLine)],
    [
      'Unique Students',
      expCount,
      'Total Papers',
      `${totalAttempted} (~${avgPapers}/student)`,
      'Imp Papers',
      totalImpPapers,
      'Supp Papers',
      totalSuppPapers
    ],
    [
      'Passed Semester',
      isGazetteUploaded ? totalFinalPass : 'Requires Result Gazette',
      'Failed Semester',
      isGazetteUploaded ? failedStudents : 'Requires Result Gazette',
      'Rescued (Mod)',
      isGazetteUploaded ? totalRescued : 'Requires Result Gazette',
      'Raw Passed (0 Mod)',
      isGazetteUploaded ? totalRawPass : 'Requires Result Gazette'
    ],
    []
  ];

  const studentTextRows = [];
  const studentHeaderCols = [
    'Seat Number',
    'PRN',
    'Program / Term',
    'Faculty',
    'College',
    'Attempted',
    'Passed',
    'Failed',
    'Our Mod Total',
    'Raw Result',
    'Semester Result'
  ];
  const courseHeaderCols = [
    'Course Code',
    'Course Name',
    'Attempt',
    'ESE-TH',
    'CE-TH',
    'ESE-PR',
    'CE-PR',
    'CE Total',
    'ESE (Marks / Min)',
    'Overall (Marks / Min)',
    'ESE Pass',
    'Overall Pass',
    'Mod Awarded',
    'Course Result'
  ];

  for (let i = 0; i < students.length; i++) {
    const st = students[i];
    viewAoa.push(studentHeaderCols);
    const dataRowIdx = viewAoa.length;
    studentTextRows.push(dataRowIdx);
    viewAoa.push([
      safeExcelText(st.seatNumber || '-'),
      safeExcelText(st.prn || '-'),
      safeExcelText(st.program || '-'),
      safeExcelText(st.faculty || '-'),
      safeExcelText(st.college || '-'),
      safeExcelText(formatAttemptedSummary(st)),
      st.finalPassedCourses || 0,
      st.finalFailedCourses || 0,
      safeExcelText(formatModTotalLabel(st)),
      safeExcelText(st.rawSemesterResult || '—'),
      safeExcelText(formatSemesterResultText(st, isGazetteUploaded))
    ]);

    const pendingNote = st.pendingGazetteBacklogs && st.pendingGazetteBacklogs.length > 0
      ? `Outstanding Gazette Backlogs (${st.pendingGazetteBacklogs.length}): ${st.pendingGazetteBacklogs.join(', ')}`
      : st.hasGazetteAssurance
        ? 'All Gazette Backlog Requirements Satisfied'
        : '';
    viewAoa.push([
      safeExcelText(formatBreakdownTitle(st)),
      safeExcelText(pendingNote)
    ]);
    viewAoa.push(courseHeaderCols);

    const courses = Array.isArray(st.courses) ? st.courses : [];
    for (let j = 0; j < courses.length; j++) {
      const c = courses[j];
      const modText = c.modMarks > 0 ? `+${c.modMarks}` : 0;
      viewAoa.push([
        safeExcelText(c.courseCode || '-'),
        safeExcelText(c.courseName || '-'),
        safeExcelText(formatAttemptLabel(c)),
        safeExcelText(formatCompCellText(c, c.eseThObtained, c.eseThMax, 'ESE-TH')),
        safeExcelText(formatCompCellText(c, c.ceThObtained, c.ceThMax, 'CE-TH')),
        safeExcelText(formatCompCellText(c, c.esePrObtained, c.esePrMax, 'ESE-PR')),
        safeExcelText(formatCompCellText(c, c.cePrObtained, c.cePrMax, 'CE-PR')),
        safeExcelText(formatCeTotalCellText(c)),
        safeExcelText(formatEseMarksMinText(c)),
        safeExcelText(formatOverallMarksMinText(c)),
        safeExcelText(c.esePass || '-'),
        safeExcelText(c.overallPass || '-'),
        modText,
        safeExcelText(formatCourseResultText(c))
      ]);
    }
    viewAoa.push([]);
  }

  const wsView = XLSX.utils.aoa_to_sheet(viewAoa);
  for (let i = 0; i < studentTextRows.length; i++) {
    forceTextAtRowCols(wsView, studentTextRows[i], [0, 1]);
  }
  wsView['!cols'] = [
    { wch: 18 },
    { wch: 30 },
    { wch: 38 },
    { wch: 18 },
    { wch: 22 },
    { wch: 18 },
    { wch: 12 },
    { wch: 14 },
    { wch: 20 },
    { wch: 22 },
    { wch: 20 },
    { wch: 14 },
    { wch: 13 },
    { wch: 28 }
  ];
  XLSX.utils.book_append_sheet(wb, wsView, 'Complete_Breakdown_View');

  // ---------------------------------------------------------------------------
  // Sheet 2: Course_Breakdown_Flat (Filterable / pivotable one-row-per-course)
  // ---------------------------------------------------------------------------
  const flatHeaders = [
    'Seat Number',
    'PRN',
    'Faculty',
    'College',
    'Program / Term',
    'Student Attempted',
    'Student Passed',
    'Student Failed',
    'Our Mod Total',
    'Event Mod',
    'Regular Mod',
    'Raw Result',
    'Semester Result',
    'Course Code',
    'Course Name',
    'Attempt',
    'ESE-TH',
    'CE-TH',
    'ESE-PR',
    'CE-PR',
    'CE Total',
    'ESE (Marks / Min)',
    'Overall (Marks / Min)',
    'ESE Pass',
    'Overall Pass',
    'Mod Awarded',
    'Course Result',
    'CF Components',
    'Gazette Status',
    'Pending Gazette Backlogs'
  ];

  const flatRows = [];
  for (let i = 0; i < students.length; i++) {
    const st = students[i];
    const semResult = formatSemesterResultText(st, isGazetteUploaded);
    const pendingBacklogs = (st.pendingGazetteBacklogs || []).join(', ');
    const courses = Array.isArray(st.courses) ? st.courses : [];
    const baseCols = [
      safeExcelText(st.seatNumber || '-'),
      safeExcelText(st.prn || '-'),
      safeExcelText(st.faculty || '-'),
      safeExcelText(st.college || '-'),
      safeExcelText(st.program || '-'),
      st.totalCourses || 0,
      st.finalPassedCourses || 0,
      st.finalFailedCourses || 0,
      st.totalModerationMarks || 0,
      st.eventModerationMarks || 0,
      st.regularModerationMarks || 0,
      safeExcelText(st.rawSemesterResult || '—'),
      safeExcelText(semResult)
    ];

    if (courses.length === 0) {
      flatRows.push([
        ...baseCols,
        '-', '-', '-', '-', '-', '-', '-', '-', '-', '-', '-', '-', 0, '-', '-', '-',
        safeExcelText(pendingBacklogs || '-')
      ]);
      continue;
    }

    for (let j = 0; j < courses.length; j++) {
      const c = courses[j];
      const cfList = (c.carriedForwardComponents || []).join(', ');
      flatRows.push([
        ...baseCols,
        safeExcelText(c.courseCode || '-'),
        safeExcelText(c.courseName || '-'),
        safeExcelText(formatAttemptLabel(c)),
        safeExcelText(formatCompCellText(c, c.eseThObtained, c.eseThMax, 'ESE-TH')),
        safeExcelText(formatCompCellText(c, c.ceThObtained, c.ceThMax, 'CE-TH')),
        safeExcelText(formatCompCellText(c, c.esePrObtained, c.esePrMax, 'ESE-PR')),
        safeExcelText(formatCompCellText(c, c.cePrObtained, c.cePrMax, 'CE-PR')),
        safeExcelText(formatCeTotalCellText(c)),
        safeExcelText(formatEseMarksMinText(c)),
        safeExcelText(formatOverallMarksMinText(c)),
        safeExcelText(c.esePass || '-'),
        safeExcelText(c.overallPass || '-'),
        c.modMarks || 0,
        safeExcelText(formatCourseResultText(c)),
        safeExcelText(cfList || '-'),
        safeExcelText(formatGazetteStatusText(c)),
        safeExcelText(pendingBacklogs || '-')
      ]);
    }
  }

  const flatAoa = [flatHeaders, ...flatRows];
  const wsFlat = XLSX.utils.aoa_to_sheet(flatAoa);
  forceTextCells(wsFlat, [0, 1], 1);
  wsFlat['!autofilter'] = {
    ref: XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: Math.max(flatAoa.length - 1, 0), c: flatHeaders.length - 1 }
    })
  };
  wsFlat['!cols'] = [
    { wch: 16 }, { wch: 20 }, { wch: 24 }, { wch: 28 }, { wch: 40 },
    { wch: 16 }, { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 12 }, { wch: 12 },
    { wch: 18 }, { wch: 26 },
    { wch: 16 }, { wch: 34 }, { wch: 15 }, { wch: 13 }, { wch: 13 },
    { wch: 13 }, { wch: 13 }, { wch: 13 }, { wch: 18 }, { wch: 20 },
    { wch: 11 }, { wch: 12 }, { wch: 13 }, { wch: 26 }, { wch: 18 },
    { wch: 28 }, { wch: 28 }
  ];
  XLSX.utils.book_append_sheet(wb, wsFlat, 'Course_Breakdown_Flat');

  // ---------------------------------------------------------------------------
  // Sheet 3: Student_Semester_Results (Backward-compatible 19-column summary)
  // ---------------------------------------------------------------------------
  const summaryHeaders = [
    'Faculty',
    'College',
    'Program Term Name',
    'Seat Number',
    'PRN',
    'Papers Attempted',
    'Improvement Papers',
    'Supplementary Papers',
    'Papers Passed',
    'Papers Failed',
    'Heldback / Missing Papers',
    'Raw Semester Result (0 Mod)',
    'Final Semester Result',
    'Semester Rescued via Moderation',
    'Regular Event Mod (Gazette)',
    'Supplementary Event Mod',
    'Our Mod Total (Regular + Supp)',
    'Failed Courses List',
    'All Attempted Courses Breakdown'
  ];

  const summaryRows = students.map((st) => {
    const failedCurrent = (st.courses || [])
      .filter((c) => c.coursePass === 'Fail')
      .map((c) => `${c.courseCode} (${c.courseName})`);
    const allPending = [
      ...failedCurrent,
      ...(st.pendingGazetteBacklogs || []).map((b) => `${b} (Pending Gazette Backlog)`)
    ];
    const failedList = allPending.join('; ');
    const coursesSummary = (st.courses || [])
      .map((c) => {
        const typeTag = (c.isImprovement || c.attemptType === 'IMPROVEMENT') ? '[IMP]' : '[SUPP]';
        return `${c.courseCode} ${typeTag}: ${c.coursePass}${c.modMarks > 0 ? ` (+${c.modMarks} Mod)` : ''}`;
      })
      .join('; ');
    const heldInfo = st.isHeldback
      ? `Heldback (${st.heldbackReason || 'Term-level'})`
      : st.heldCourses > 0
        ? `${st.heldCourses} Missing Component`
        : '0';

    return [
      safeExcelText(st.faculty),
      safeExcelText(st.college || '-'),
      safeExcelText(st.program),
      safeExcelText(st.seatNumber),
      safeExcelText(st.prn),
      st.totalCourses || 0,
      st.improvementCourses || 0,
      st.supplementaryCourses || 0,
      st.finalPassedCourses || 0,
      st.finalFailedCourses || 0,
      safeExcelText(heldInfo),
      safeExcelText(st.rawSemesterResult || ''),
      safeExcelText(st.semesterResult || ''),
      st.isRescuedSemester ? 'Yes (Rescued)' : isGazetteUploaded ? 'No' : '',
      st.regularModerationMarks || 0,
      st.eventModerationMarks || 0,
      st.totalModerationMarks || 0,
      safeExcelText(failedList || 'None (All Passed)'),
      safeExcelText(coursesSummary)
    ];
  });

  const rawPct = expCount > 0 ? ((totalRawPass / expCount) * 100).toFixed(1) : '0.0';
  const finalPct = expCount > 0 ? ((totalFinalPass / expCount) * 100).toFixed(1) : '0.0';
  const resPct = expCount > 0 ? ((totalRescued / expCount) * 100).toFixed(1) : '0.0';
  const failPct = expCount > 0 ? ((failedStudents / expCount) * 100).toFixed(1) : '0.0';

  const totalRow = [
    `TOTAL EXPORTED STUDENTS: ${expCount}`,
    '-',
    '-',
    '-',
    '-',
    totalAttempted,
    totalImpPapers,
    totalSuppPapers,
    totalPassed,
    totalFailed,
    `${totalHeld} Held (${totalHeldback} Heldback)`,
    isGazetteUploaded ? `${totalRawPass} Passed (${rawPct}%)` : '-',
    isGazetteUploaded ? `${totalFinalPass} Passed (${finalPct}%)` : '-',
    isGazetteUploaded ? `+${totalRescued} Rescued (${resPct}%)` : '-',
    '-',
    '-',
    '-',
    isGazetteUploaded ? `${failedStudents} Failed (${failPct}%)` : '-',
    '-'
  ];

  const summaryAoa = [summaryHeaders, ...summaryRows, totalRow];
  const wsSummary = XLSX.utils.aoa_to_sheet(summaryAoa);
  forceTextCells(wsSummary, [3, 4], 1);
  wsSummary['!autofilter'] = {
    ref: XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: Math.max(summaryAoa.length - 2, 0), c: summaryHeaders.length - 1 }
    })
  };
  wsSummary['!cols'] = [
    { wch: 24 }, { wch: 26 }, { wch: 28 }, { wch: 16 }, { wch: 20 },
    { wch: 16 }, { wch: 18 }, { wch: 20 }, { wch: 14 }, { wch: 14 },
    { wch: 24 }, { wch: 24 }, { wch: 24 }, { wch: 22 }, { wch: 20 },
    { wch: 20 }, { wch: 22 }, { wch: 40 }, { wch: 65 }
  ];
  XLSX.utils.book_append_sheet(wb, wsSummary, 'Student_Semester_Results');

  return {
    wb,
    studentCount: expCount,
    courseRowCount: flatRows.length
  };
};
