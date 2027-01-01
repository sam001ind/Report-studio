import { createReportPdf } from './pdf/reportPdf';
import autoTable from 'jspdf-autotable';
import { emblemBase64 } from '../assets/emblemBase64';
import {
  buildOfficialCourseReportRows,
  inferOfficialExamTitle,
  groupCoursesBySubject
} from './adesSimulationHelpers';

export const OFFICIAL_FOOTNOTE_LINE1 =
  'A student is considered passed if he/she has marks above ESE Min marks ( Total ESE-TH + ESE-PR as applicable) and Total Min marks';
export const OFFICIAL_FOOTNOTE_LINE2 = '(Combination of ESE TH, ESE PR, CE-TH, CE-PR)';

const A4_LANDSCAPE_WIDTH = 841.89;
const PAGE_MARGIN_X = 28;
const EMBLEM_WIDTH = 48;
const EMBLEM_HEIGHT = 52.5; // 149x163 aspect (~0.914)

const COLUMN_HEADERS = [
  'Course Name',
  'Total Registered',
  'Total Passed',
  'Pass Percentage of Course',
  '+1', '+2', '+3', '+4', '+5', '+6', '+7', '+8', '+9', '+10',
  'Absent',
  'Malpractice',
  'Remarks'
];

const COLUMN_STYLES = {
  0: { cellWidth: 171, halign: 'left', cellPadding: { top: 5, right: 4, bottom: 5, left: 4 } },
  1: { cellWidth: 56, halign: 'left' },
  2: { cellWidth: 44, halign: 'left' },
  3: { cellWidth: 82, halign: 'left' },
  4: { cellWidth: 28, halign: 'left', cellPadding: { top: 5, right: 2, bottom: 5, left: 2 } },
  5: { cellWidth: 28, halign: 'left', cellPadding: { top: 5, right: 2, bottom: 5, left: 2 } },
  6: { cellWidth: 28, halign: 'left', cellPadding: { top: 5, right: 2, bottom: 5, left: 2 } },
  7: { cellWidth: 28, halign: 'left', cellPadding: { top: 5, right: 2, bottom: 5, left: 2 } },
  8: { cellWidth: 28, halign: 'left', cellPadding: { top: 5, right: 2, bottom: 5, left: 2 } },
  9: { cellWidth: 28, halign: 'left', cellPadding: { top: 5, right: 2, bottom: 5, left: 2 } },
  10: { cellWidth: 28, halign: 'left', cellPadding: { top: 5, right: 2, bottom: 5, left: 2 } },
  11: { cellWidth: 28, halign: 'left', cellPadding: { top: 5, right: 2, bottom: 5, left: 2 } },
  12: { cellWidth: 28, halign: 'left', cellPadding: { top: 5, right: 2, bottom: 5, left: 2 } },
  13: { cellWidth: 28, halign: 'left', cellPadding: { top: 5, right: 2, bottom: 5, left: 2 } },
  14: { cellWidth: 40, halign: 'left', cellPadding: { top: 5, right: 3, bottom: 5, left: 3 } },
  15: { cellWidth: 60, halign: 'left', cellPadding: { top: 5, right: 3, bottom: 5, left: 3 } },
  16: { cellWidth: 52, halign: 'left', cellPadding: { top: 5, right: 4, bottom: 5, left: 4 } }
};

const drawUniversityHeader = (doc) => {
  const centerX = A4_LANDSCAPE_WIDTH / 2;
  doc.addImage(emblemBase64, 'PNG', centerX - EMBLEM_WIDTH / 2, 36, EMBLEM_WIDTH, EMBLEM_HEIGHT);

  doc.setFont('times', 'normal');
  doc.setTextColor(0, 0, 0);
  doc.setFontSize(14);
  doc.text('Kannur University', centerX, 108, { align: 'center' });
  doc.setFontSize(13.5);
  doc.text('(Examination Branch)', centerX, 128, { align: 'center' });
};

const drawPassRuleFootnote = (doc, y) => {
  const centerX = A4_LANDSCAPE_WIDTH / 2;
  doc.setFont('times', 'normal');
  doc.setTextColor(0, 0, 0);
  doc.setFontSize(11.5);
  doc.text(OFFICIAL_FOOTNOTE_LINE1, centerX, y, { align: 'center' });
  doc.text(OFFICIAL_FOOTNOTE_LINE2, centerX, y + 16, { align: 'center' });
};

const buildTableHead = (bannerTitle) => [
  [
    {
      content: bannerTitle,
      colSpan: 17,
      styles: {
        halign: 'center',
        valign: 'middle',
        fontStyle: 'normal',
        fontSize: 13,
        cellPadding: { top: 5, right: 4, bottom: 5, left: 4 }
      }
    }
  ],
  COLUMN_HEADERS
];

const getSharedTableOptions = (bannerTitle) => ({
  head: buildTableHead(bannerTitle),
  theme: 'grid',
  margin: { left: PAGE_MARGIN_X, right: PAGE_MARGIN_X },
  styles: {
    font: 'times',
    fontStyle: 'normal',
    fontSize: 11,
    textColor: [0, 0, 0],
    fillColor: [255, 255, 255],
    lineColor: [0, 0, 0],
    lineWidth: 0.65,
    valign: 'middle',
    cellPadding: { top: 5, right: 3, bottom: 5, left: 3 }
  },
  headStyles: {
    font: 'times',
    fontStyle: 'normal',
    fontSize: 10.5,
    textColor: [0, 0, 0],
    fillColor: [255, 255, 255],
    lineColor: [0, 0, 0],
    lineWidth: 0.65,
    valign: 'middle',
    halign: 'left'
  },
  columnStyles: COLUMN_STYLES
});

const slugifyFileName = (text, fallback = 'Course_Statistics') =>
  String(text || '')
    .replace(/[^\p{L}\p{M}\p{N}\p{Cf}_-]+/gu, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 65) || fallback;

const renderCourseReportSection = (
  doc,
  {
    courses,
    bannerTitle,
    customTitle = '',
    programFilter = 'ALL',
    layout = 'per-course',
    includeHeldRemarks = true,
    isFirstSection = true,
    subjectSuffix = ''
  }
) => {
  const rows = buildOfficialCourseReportRows(courses, { includeHeldRemarks });

  if (rows.length === 0) {
    if (!isFirstSection) doc.addPage();
    drawUniversityHeader(doc);
    autoTable(doc, {
      ...getSharedTableOptions(bannerTitle),
      startY: 146,
      body: [['No course records available for current filters', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '']]
    });
    drawPassRuleFootnote(doc, (doc.lastAutoTable?.finalY || 220) + 24);
    return 0;
  }

  if (layout === 'compact') {
    if (!isFirstSection) doc.addPage();
    drawUniversityHeader(doc);
    autoTable(doc, {
      ...getSharedTableOptions(bannerTitle),
      startY: 146,
      margin: { top: 38, right: PAGE_MARGIN_X, bottom: 58, left: PAGE_MARGIN_X },
      showHead: 'everyPage',
      rowPageBreak: 'avoid',
      body: rows.map((r) => r.cells),
      didDrawPage: () => {
        const pageHeight = doc.internal.pageSize.getHeight();
        drawPassRuleFootnote(doc, pageHeight - 38);
        doc.setFontSize(9.5);
        doc.text(`Page ${doc.getNumberOfPages()}`, A4_LANDSCAPE_WIDTH - PAGE_MARGIN_X, pageHeight - 14, { align: 'right' });
      }
    });
  } else {
    rows.forEach((row, idx) => {
      if (!isFirstSection || idx > 0) doc.addPage();
      drawUniversityHeader(doc);
      const basePageBanner = customTitle || inferOfficialExamTitle([row], programFilter);
      const pageBanner = subjectSuffix ? `${basePageBanner}${subjectSuffix}` : basePageBanner;
      autoTable(doc, {
        ...getSharedTableOptions(pageBanner),
        startY: 146,
        body: [row.cells]
      });
      const tableBottomY = doc.lastAutoTable?.finalY || 280;
      drawPassRuleFootnote(doc, Math.min(tableBottomY + 24, 540));
    });
  }

  return rows.length;
};

/**
 * Generates Kannur University Official Course-Wise Pass Statistics PDF (+1 to +10).
 * Supports both 'per-course' (1 course per page, matching official template) and 'compact' (multi-row table).
 */
export const generateOfficialCourseStatisticsPdf = (
  courseSimulationData = [],
  {
    examTitle = '',
    programFilter = 'ALL',
    layout = 'per-course',
    includeHeldRemarks = true,
    autoSave = true
  } = {}
) => {
  const customTitle = (examTitle || '').trim();
  const resolvedTitle = customTitle || inferOfficialExamTitle(courseSimulationData, programFilter);

  const doc = createReportPdf({
    orientation: 'landscape',
    unit: 'pt',
    format: 'a4'
  });

  const rowCount = renderCourseReportSection(doc, {
    courses: courseSimulationData,
    bannerTitle: resolvedTitle,
    customTitle,
    programFilter,
    layout,
    includeHeldRemarks,
    isFirstSection: true
  });

  const fileName = `ADES_Course_Statistics_${slugifyFileName(resolvedTitle, 'Course_Statistics')}.pdf`;

  if (autoSave) {
    doc.save(fileName);
  }

  return {
    doc,
    fileName,
    rowCount,
    pageCount: doc.getNumberOfPages()
  };
};

/**
 * Generates Subject-Wise Pass Statistics PDF grouped by subject stem (e.g. AAM - Aviation and Airport Management).
 * Supports filtering to one subjectCode ('AAM') or generating a multi-subject grouped PDF ('ALL').
 */
export const generateSubjectCourseStatisticsPdf = (
  courseSimulationData = [],
  {
    subjectCode = 'ALL',
    examTitle = '',
    programFilter = 'ALL',
    layout = 'compact',
    includeHeldRemarks = true,
    autoSave = true
  } = {}
) => {
  const customTitle = (examTitle || '').trim();
  const allGroups = groupCoursesBySubject(courseSimulationData);
  const selectedGroups = subjectCode && subjectCode !== 'ALL'
    ? allGroups.filter((g) => g.subjectCode === subjectCode)
    : allGroups;

  const doc = createReportPdf({
    orientation: 'landscape',
    unit: 'pt',
    format: 'a4'
  });

  let totalRows = 0;
  if (selectedGroups.length === 0) {
    const emptyBanner = customTitle || inferOfficialExamTitle(courseSimulationData, programFilter);
    renderCourseReportSection(doc, {
      courses: [],
      bannerTitle: emptyBanner,
      customTitle,
      programFilter,
      layout: 'compact',
      includeHeldRemarks,
      isFirstSection: true
    });
  } else {
    selectedGroups.forEach((group, idx) => {
      const baseTitle = customTitle || inferOfficialExamTitle(group.courses, programFilter);
      const subjectSuffix = ` - Subject: ${group.displayLabel}`;
      totalRows += renderCourseReportSection(doc, {
        courses: group.courses,
        bannerTitle: `${baseTitle}${subjectSuffix}`,
        customTitle,
        programFilter,
        layout,
        includeHeldRemarks,
        isFirstSection: idx === 0,
        subjectSuffix
      });
    });
  }

  const fileSlug = selectedGroups.length === 1
    ? slugifyFileName(selectedGroups[0].displayLabel, selectedGroups[0].subjectCode)
    : (subjectCode && subjectCode !== 'ALL' ? slugifyFileName(subjectCode) : 'All_Subjects');
  const fileName = `ADES_Subject_Statistics_${fileSlug}.pdf`;

  if (autoSave) {
    doc.save(fileName);
  }

  return {
    doc,
    fileName,
    subjectCount: selectedGroups.length,
    rowCount: totalRows,
    pageCount: doc.getNumberOfPages(),
    subjectGroups: selectedGroups
  };
};
