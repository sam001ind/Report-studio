/**
 * Report Template Studio — Pure ESM Core Engine (Node-testable)
 *
 * Powers multi-sheet workbook parsing, smart column type detection,
 * filtering, sorting, deduplication, pivot aggregation, computed columns,
 * formatting, conditional highlighting, KPI cards, summary rows,
 * PDF column auto-fit, and legacy template/pipeline migration.
 */
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { readWorkbook, isGuideSheet } from './readWorkbook.js';
import { parseFlexibleDate } from './paymentReconciliationHelpers.js';
import { sanitizeSpreadsheetRows, validateUploadedFile } from './securityGuard.js';
import {
  applyDerivedFields,
  applyAdvancedPivot,
  applyLookupJoin,
  buildEnrolmentPackConfig
} from './reportStudioAnalytics.js';

const MAX_UPLOAD_BYTES = 100 * 1024 * 1024;
const ALLOWED_EXTENSIONS = [
  '.xlsx', '.xls', '.csv', '.xlsm', '.tsv', '.txt', '.html', '.htm', '.xml', '.xlsb', '.ods', '.zip'
];

// ---------------------------------------------------------------------------
// 1. THEME PRESETS & CONDITIONAL STYLE PRESETS
// ---------------------------------------------------------------------------

export const REPORT_THEME_PRESETS = {
  executive: {
    id: 'executive',
    name: 'Executive Navy',
    headerBg: '#0f172a',
    headerColor: '#ffffff',
    borderColor: '#cbd5e1',
    zebra: true,
    zebraBg: '#f8fafc',
    accentColor: '#0284c7',
    borderStyle: 'grid',
    fontSize: 8.5,
    density: 'normal'
  },
  institutional: {
    id: 'institutional',
    name: 'Institutional Teal',
    headerBg: '#0f766e',
    headerColor: '#ffffff',
    borderColor: '#99f6e4',
    zebra: true,
    zebraBg: '#f0fdfa',
    accentColor: '#0f766e',
    borderStyle: 'grid',
    fontSize: 8.5,
    density: 'normal'
  },
  minimal: {
    id: 'minimal',
    name: 'Modern Minimal',
    headerBg: '#f8fafc',
    headerColor: '#0f172a',
    borderColor: '#e2e8f0',
    zebra: false,
    zebraBg: '#ffffff',
    accentColor: '#334155',
    borderStyle: 'horizontal',
    fontSize: 8.5,
    density: 'spacious'
  },
  slate: {
    id: 'slate',
    name: 'Classic Slate',
    headerBg: '#e2e8f0',
    headerColor: '#0f172a',
    borderColor: '#64748b',
    zebra: true,
    zebraBg: '#f8fafc',
    accentColor: '#475569',
    borderStyle: 'grid',
    fontSize: 8,
    density: 'compact'
  },
  emerald: {
    id: 'emerald',
    name: 'Finance Emerald',
    headerBg: '#065f46',
    headerColor: '#ffffff',
    borderColor: '#a7f3d0',
    zebra: true,
    zebraBg: '#ecfdf5',
    accentColor: '#059669',
    borderStyle: 'horizontal',
    fontSize: 8.5,
    density: 'normal'
  }
};

export const CONDITIONAL_STYLE_PRESETS = {
  red: { id: 'red', label: 'Alert Red', bg: '#fee2e2', color: '#991b1b', bold: true },
  green: { id: 'green', label: 'Success Green', bg: '#dcfce7', color: '#166534', bold: true },
  amber: { id: 'amber', label: 'Warning Amber', bg: '#fef3c7', color: '#92400e', bold: true },
  blue: { id: 'blue', label: 'Info Blue', bg: '#dbeafe', color: '#1e40af', bold: false }
};

export const PAGE_SIZES_MM = {
  A4: { w: 210, h: 297, label: 'A4 (210 × 297 mm)', excelPaperSize: 9 },
  A3: { w: 297, h: 420, label: 'A3 (297 × 420 mm)', excelPaperSize: 8 },
  Letter: { w: 215.9, h: 279.4, label: 'US Letter (8.5 × 11 in)', excelPaperSize: 1 },
  Legal: { w: 215.9, h: 355.6, label: 'US Legal (8.5 × 14 in)', excelPaperSize: 5 }
};

export const MARGIN_PRESETS_MM = {
  compact: 10,
  normal: 14,
  wide: 18
};

export const DENSITY_OPTIONS = {
  compact: { pdfPadding: 1.8, previewPadding: '4px 6px', excelRowHeight: 16 },
  normal: { pdfPadding: 2.6, previewPadding: '6px 8px', excelRowHeight: 19 },
  spacious: { pdfPadding: 3.6, previewPadding: '9px 10px', excelRowHeight: 23 }
};

// ---------------------------------------------------------------------------
// 2. DEFAULT TEMPLATE, BLUEPRINTS & SAMPLE DATASET
// ---------------------------------------------------------------------------

export const makeDefaultColumn = (overrides = {}) => ({
  id: overrides.id || `col_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
  label: 'Column',
  kind: 'field', // 'field' | 'slNo' | 'combine' | 'formula' | 'date_part' | 'static' | 'blank'
  field: '',
  combineCols: [],
  separator: ' - ',
  prefix: '',
  suffix: '',
  formulaOp: 'ADD', // 'ADD' | 'SUBTRACT' | 'MULTIPLY' | 'DIVIDE' | 'PERCENT'
  colA: '',
  colB: '',
  constantVal: '',
  datePart: 'formatted_date', // 'formatted_date' | 'day_of_week' | 'day_of_month' | 'month' | 'year'
  staticText: '',
  width: 30,
  align: 'left', // 'left' | 'center' | 'right'
  bold: false,
  format: 'auto', // 'auto'|'text'|'integer'|'decimal2'|'currency_inr'|'currency_usd'|'percent'|'date_dmy'|'upper'|'title'
  summary: 'none', // 'none' | 'sum' | 'avg' | 'count' | 'min' | 'max'
  visible: true,
  ...overrides
});

export const DEFAULT_STUDIO_TEMPLATE = {
  pageSize: 'A4',
  orientation: 'portrait',
  margins: 'normal',
  autoFitColumns: true,
  logo: {
    show: false,
    src: '',
    position: 'left',
    width: 16
  },
  secondaryLogo: {
    show: false,
    src: '',
    width: 16
  },
  headerStyle: 'accent_line', // 'accent_line' | 'double_rule' | 'banner_box' | 'none'
  metaFields: {
    show: false,
    items: [
      { id: 'm1', label: 'Ref No', value: '' },
      { id: 'm2', label: 'Date', value: '{{date}}' }
    ]
  },
  narrative: {
    showIntro: false,
    introTitle: 'Executive Summary',
    introText: '',
    introBoxed: true,
    showOutro: false,
    outroTitle: 'Notes & Remarks',
    outroText: '',
    outroBoxed: false
  },
  watermark: {
    show: false,
    text: 'CONFIDENTIAL',
    opacity: 0.12,
    color: '#64748b'
  },
  headersList: [
    { id: 'h1', text: 'Custom Data Report', size: 15, bold: true, italic: false, align: 'center', color: '#0f172a', font: 'helvetica' },
    { id: 'h2', text: 'Generated on {{date}} • {{count}} Records', size: 9.5, bold: false, italic: false, align: 'center', color: '#475569', font: 'helvetica' }
  ],
  showHeaderDivider: true,
  kpiCards: {
    show: false,
    items: []
  },
  tableColumns: [
    makeDefaultColumn({ id: 'c_sl', label: 'Sl No', kind: 'slNo', width: 12, align: 'center', bold: true }),
    makeDefaultColumn({ id: 'c_id', label: 'Record ID', kind: 'field', field: 'Record ID', width: 32, align: 'center', bold: true, format: 'text' }),
    makeDefaultColumn({ id: 'c_name', label: 'Name', kind: 'field', field: 'Name', width: 38, align: 'left', bold: true }),
    makeDefaultColumn({ id: 'c_dept', label: 'Department', kind: 'field', field: 'Department', width: 30, align: 'left' }),
    makeDefaultColumn({ id: 'c_qty', label: 'Quantity', kind: 'field', field: 'Quantity', width: 18, align: 'right', format: 'integer', summary: 'sum' }),
    makeDefaultColumn({ id: 'c_amt', label: 'Amount', kind: 'field', field: 'Amount', width: 24, align: 'right', format: 'currency_inr', summary: 'sum' }),
    makeDefaultColumn({ id: 'c_status', label: 'Status', kind: 'field', field: 'Status', width: 22, align: 'center' })
  ],
  tableTheme: { preset: 'executive', ...REPORT_THEME_PRESETS.executive },
  filters: [],
  filterMode: 'AND',
  sortBy: [],
  dedupeBy: '',
  derivedFields: [],
  pivot: {
    enabled: false,
    mode: 'summary', // 'summary' | 'crosstab'
    groupCol: '',
    rowCols: [],
    colPivotFields: [],
    nestedColPivot: false,
    valueAgg: 'count',
    valueCol: '',
    includeRowTotal: true,
    includeRowPct: false,
    maxCategories: 15,
    includeOthers: true,
    metrics: []
  },
  lookupJoin: {
    enabled: false,
    tableName: 'Reference / Capacity Master',
    joinStage: 'after_pivot', // 'after_pivot' | 'before_pivot'
    keyMappings: [],
    bringCols: [],
    varianceMetrics: [],
    inlineRows: [],
    inlineColumns: [],
    saveInlineInTemplate: false
  },
  sections: [],
  groupBy: 'none',
  groupSort: 'asc', // 'asc' | 'desc' | 'count_desc'
  showGroupBanner: true,
  pageBreakPerGroup: true,
  excelGroupMode: 'separate_sheets', // 'separate_sheets' | 'single_sheet' | 'active_group'
  includeSummarySheet: true,
  conditionalRules: [],
  showTotalCount: true,
  footer: {
    show: true,
    leftText: '',
    showDate: true,
    showPageNumbers: true
  },
  signatures: {
    show: false,
    labels: ['Prepared By', 'Verified By', 'Approved By']
  }
};

export const cloneTemplate = (tpl) => JSON.parse(JSON.stringify(tpl));

export const STUDIO_BLUEPRINTS = [
  {
    id: 'blank_table',
    name: 'Clean Tabular Report',
    description: 'Minimal navy-header table ready for any uploaded Excel sheet, CSV, or TSV file.',
    category: 'General',
    accent: '#0284c7',
    buildConfig: () => cloneTemplate(DEFAULT_STUDIO_TEMPLATE)
  },
  {
    id: 'institutional_report',
    name: 'Official Institutional Statement',
    description: 'Formal teal header block with crest placeholder, divider line, KPI strip, and signature lines.',
    category: 'Official',
    accent: '#0f766e',
    buildConfig: () => ({
      ...cloneTemplate(DEFAULT_STUDIO_TEMPLATE),
      orientation: 'landscape',
      logo: { show: false, src: '', position: 'left', width: 18 },
      headersList: [
        { id: 'h1', text: 'Institution / Organization Name', size: 15, bold: true, italic: false, align: 'center', color: '#0f172a', font: 'helvetica' },
        { id: 'h2', text: 'Department / Office Division', size: 11, bold: true, italic: false, align: 'center', color: '#0f766e', font: 'helvetica' },
        { id: 'h3', text: 'Consolidated Statement • {{count}} Records ({{date}})', size: 9.5, bold: false, italic: false, align: 'center', color: '#475569', font: 'helvetica' }
      ],
      showHeaderDivider: true,
      kpiCards: { show: true, items: [] },
      tableTheme: { preset: 'institutional', ...REPORT_THEME_PRESETS.institutional },
      signatures: { show: true, labels: ['Prepared By', 'Verified By', 'Authorized Signatory'] }
    })
  },
  {
    id: 'grouped_summary',
    name: 'Grouped Summary & Totals',
    description: 'Splits records by category into separate PDF pages and Excel tabs with subtotals and Overview index.',
    category: 'Analytics',
    accent: '#059669',
    buildConfig: () => ({
      ...cloneTemplate(DEFAULT_STUDIO_TEMPLATE),
      orientation: 'portrait',
      headersList: [
        { id: 'h1', text: 'Grouped Summary Report', size: 15, bold: true, italic: false, align: 'center', color: '#065f46', font: 'helvetica' },
        { id: 'h2', text: 'Category: {{group}} • {{count}} Records', size: 10, bold: true, italic: false, align: 'center', color: '#334155', font: 'helvetica' }
      ],
      kpiCards: { show: true, items: [] },
      groupBy: 'Department',
      showGroupBanner: true,
      pageBreakPerGroup: true,
      excelGroupMode: 'separate_sheets',
      includeSummarySheet: true,
      tableTheme: { preset: 'emerald', ...REPORT_THEME_PRESETS.emerald }
    })
  },
  {
    id: 'attendance_register',
    name: 'Register / Sign-Off Sheet',
    description: 'Crisp bordered sheet with compact spacing, blank Signature column, and print-ready sign-off footer.',
    category: 'Printable',
    accent: '#475569',
    buildConfig: () => ({
      ...cloneTemplate(DEFAULT_STUDIO_TEMPLATE),
      orientation: 'portrait',
      margins: 'compact',
      headersList: [
        { id: 'h1', text: 'Attendance / Verification Register', size: 14, bold: true, italic: false, align: 'center', color: '#0f172a', font: 'helvetica' },
        { id: 'h2', text: 'Date: {{date}} • Total Listed: {{count}}', size: 9.5, bold: false, italic: false, align: 'center', color: '#475569', font: 'helvetica' }
      ],
      tableColumns: [
        makeDefaultColumn({ id: 'c_sl', label: 'Sl No', kind: 'slNo', width: 12, align: 'center', bold: true }),
        makeDefaultColumn({ id: 'c_id', label: 'Record ID', kind: 'field', field: 'Record ID', width: 38, align: 'center', bold: true, format: 'text' }),
        makeDefaultColumn({ id: 'c_name', label: 'Name', kind: 'field', field: 'Name', width: 52, align: 'left', bold: true }),
        makeDefaultColumn({ id: 'c_dept', label: 'Department', kind: 'field', field: 'Department', width: 34, align: 'left' }),
        makeDefaultColumn({ id: 'c_sig', label: 'Signature', kind: 'blank', width: 38, align: 'center' })
      ],
      tableTheme: { preset: 'slate', ...REPORT_THEME_PRESETS.slate },
      signatures: { show: true, labels: ['Prepared By', 'Invigilator / Verifier'] }
    })
  },
  {
    id: 'crosstab_matrix',
    name: '2D Cross-Tab Matrix Report',
    description: 'Turns any category column into side-by-side count/sum columns with row totals and % share.',
    category: 'Analytics',
    accent: '#7c3aed',
    buildConfig: () => ({
      ...cloneTemplate(DEFAULT_STUDIO_TEMPLATE),
      orientation: 'landscape',
      headersList: [
        { id: 'h1', text: 'Cross-Tab Matrix Summary', size: 15, bold: true, italic: false, align: 'center', color: '#0f172a', font: 'helvetica' },
        { id: 'h2', text: 'Rows × Category Breakdown • {{count}} Groups ({{date}})', size: 9.5, bold: false, italic: false, align: 'center', color: '#475569', font: 'helvetica' }
      ],
      kpiCards: { show: true, items: [] },
      pivot: {
        ...cloneTemplate(DEFAULT_STUDIO_TEMPLATE).pivot,
        enabled: true,
        mode: 'crosstab',
        groupCol: 'Department',
        rowCols: ['Department'],
        colPivotFields: [{ id: 'cp_status', col: 'Status', prefix: '', maxCategories: 10, includeOthers: true, sortBy: 'alpha' }],
        nestedColPivot: false,
        valueAgg: 'count',
        valueCol: '',
        includeRowTotal: true,
        includeRowPct: true,
        maxCategories: 10,
        includeOthers: true,
        metrics: []
      },
      tableTheme: { preset: 'executive', ...REPORT_THEME_PRESETS.executive }
    })
  },
  {
    id: 'actual_vs_target',
    name: 'Actual vs. Target / Capacity Variance',
    description: 'Joins a secondary target, budget, or approved intake master sheet and computes Occupancy %, Vacancy & Status.',
    category: 'Analytics',
    accent: '#0284c7',
    buildConfig: () => ({
      ...cloneTemplate(DEFAULT_STUDIO_TEMPLATE),
      orientation: 'landscape',
      headersList: [
        { id: 'h1', text: 'Actual vs. Target / Capacity Analysis', size: 15, bold: true, italic: false, align: 'center', color: '#0f172a', font: 'helvetica' },
        { id: 'h2', text: 'Variance & Occupancy Report • {{count}} Groups ({{date}})', size: 9.5, bold: false, italic: false, align: 'center', color: '#475569', font: 'helvetica' }
      ],
      kpiCards: { show: true, items: [] },
      pivot: {
        ...cloneTemplate(DEFAULT_STUDIO_TEMPLATE).pivot,
        enabled: true,
        mode: 'summary',
        groupCol: 'Department',
        rowCols: ['Department'],
        valueAgg: 'count',
        includeRowTotal: true
      },
      lookupJoin: {
        ...cloneTemplate(DEFAULT_STUDIO_TEMPLATE).lookupJoin,
        enabled: true,
        tableName: 'Target / Capacity Master',
        joinStage: 'after_pivot',
        keyMappings: [{ id: 'km_1', sourceCol: 'Department', lookupCol: 'Department' }],
        bringCols: [{ id: 'bc_1', lookupCol: 'Approved Intake', label: 'Target / Intake', agg: 'sum' }],
        varianceMetrics: [
          { id: 'vm_1', label: 'Achievement %', kind: 'ratio_pct', actualCol: 'Record Count', targetCol: 'Target / Intake' },
          { id: 'vm_2', label: 'Vacancy / Gap', kind: 'diff_target_minus_actual', actualCol: 'Record Count', targetCol: 'Target / Intake' },
          { id: 'vm_3', label: 'Capacity Status', kind: 'status_band', actualCol: 'Record Count', targetCol: 'Target / Intake' }
        ]
      },
      conditionalRules: [
        { id: 'cr_over', colId: 'Capacity Status', op: 'contains', val: 'Over-Subscribed', preset: 'red', enabled: true },
        { id: 'cr_full', colId: 'Capacity Status', op: 'contains', val: 'Full', preset: 'green', enabled: true },
        { id: 'cr_under', colId: 'Capacity Status', op: 'contains', val: 'Under-Enrolled', preset: 'amber', enabled: true }
      ],
      tableTheme: { preset: 'institutional', ...REPORT_THEME_PRESETS.institutional }
    })
  },
  {
    id: 'multi_section_pack',
    name: 'Multi-Section Executive Analytics Pack',
    description: 'Combines 3 summary & cross-tab sections into one unified multi-sheet Excel workbook and multi-page PDF.',
    category: 'Analytics',
    accent: '#0f766e',
    buildConfig: () => ({
      ...cloneTemplate(DEFAULT_STUDIO_TEMPLATE),
      orientation: 'landscape',
      kpiCards: { show: true, items: [] },
      headersList: [
        { id: 'h1', text: 'Executive Multi-Section Report Pack', size: 15, bold: true, italic: false, align: 'center', color: '#0f172a', font: 'helvetica' },
        { id: 'h2', text: 'Generated on {{date}} • {{count}} Rows', size: 9.5, bold: false, italic: false, align: 'center', color: '#475569', font: 'helvetica' }
      ],
      sections: [
        {
          id: 'sec_exec_overview',
          name: '1. Department Overview',
          subtitle: 'Record counts and financial totals per department',
          sheetName: '1_Dept_Overview',
          enabled: true,
          autoSyncColumns: true,
          filters: [],
          filterMode: 'AND',
          pivot: {
            enabled: true, mode: 'summary', groupCol: 'Department', rowCols: ['Department'],
            metrics: [{ id: 'pm_amt', col: 'Amount', agg: 'sum', label: 'Total Amount' }]
          },
          sortBy: [{ id: 's1', col: 'Record Count', dir: 'desc' }],
          groupBy: 'none',
          tableColumns: [],
          conditionalRules: []
        },
        {
          id: 'sec_exec_matrix',
          name: '2. Status Breakdown',
          subtitle: 'Department × Status cross-tab matrix',
          sheetName: '2_Status_Matrix',
          enabled: true,
          autoSyncColumns: true,
          filters: [],
          filterMode: 'AND',
          pivot: {
            enabled: true, mode: 'crosstab', groupCol: 'Department', rowCols: ['Department'],
            colPivotFields: [{ id: 'cp_s', col: 'Status', prefix: '', maxCategories: 10, includeOthers: true, sortBy: 'alpha' }],
            nestedColPivot: false, valueAgg: 'count', valueCol: '', includeRowTotal: true, includeRowPct: true, maxCategories: 10, includeOthers: true, metrics: []
          },
          sortBy: [{ id: 's2', col: 'Total', dir: 'desc' }],
          groupBy: 'none',
          tableColumns: [],
          conditionalRules: []
        },
        {
          id: 'sec_exec_region',
          name: '3. Regional Matrix',
          subtitle: 'Department × Region cross-tab breakdown',
          sheetName: '3_Regional_Matrix',
          enabled: true,
          autoSyncColumns: true,
          filters: [],
          filterMode: 'AND',
          pivot: {
            enabled: true, mode: 'crosstab', groupCol: 'Department', rowCols: ['Department'],
            colPivotFields: [{ id: 'cp_r', col: 'Region', prefix: '', maxCategories: 10, includeOthers: true, sortBy: 'alpha' }],
            nestedColPivot: false, valueAgg: 'count', valueCol: '', includeRowTotal: true, includeRowPct: false, maxCategories: 10, includeOthers: true, metrics: []
          },
          sortBy: [{ id: 's3', col: 'Total', dir: 'desc' }],
          groupBy: 'none',
          tableColumns: [],
          conditionalRules: []
        }
      ],
      tableTheme: { preset: 'institutional', ...REPORT_THEME_PRESETS.institutional }
    })
  },
  {
    id: 'enrolment_intake_pack',
    name: 'Programme Enrolment, Intake & Disaggregation Pack',
    description: 'Auto-maps admission sheets into 4 statutory tabs: Total Enrolment vs Intake, Year × Gender, First-Year Admissions, and Category/PwD/Domicile.',
    category: 'Statutory / Enrolment',
    accent: '#be123c',
    autoAdaptToDataset: 'enrolment_pack',
    buildConfig: (columns = []) => buildEnrolmentPackConfig(
      columns.length > 0 ? columns : ['Program', 'Program Code', 'Gender', 'Course Part Name', 'Admitted Under Category', 'Physical Disability', 'State', 'Country'],
      { ...cloneTemplate(DEFAULT_STUDIO_TEMPLATE), tableTheme: { preset: 'institutional', ...REPORT_THEME_PRESETS.institutional } }
    )
  }
];

export const SAMPLE_STUDIO_DATASET = {
  fileName: 'Sample_Dataset.xlsx',
  columns: ['Record ID', 'Name', 'Department', 'Region', 'Date', 'Quantity', 'Amount', 'Status'],
  rows: [
    { 'Record ID': '2026000010014501', Name: 'Aarav Nair', Department: 'Operations', Region: 'North', Date: '2026-12-02', Quantity: 12, Amount: 14500.5, Status: 'Approved' },
    { 'Record ID': '2026000010014502', Name: 'Meera Menon', Department: 'Operations', Region: 'South', Date: '2026-12-03', Quantity: 8, Amount: 9200, Status: 'Pending' },
    { 'Record ID': '2026000010014503', Name: 'Rohan Pillai', Department: 'Finance', Region: 'North', Date: '2026-12-04', Quantity: 20, Amount: 31800.75, Status: 'Approved' },
    { 'Record ID': '2026000010014504', Name: 'Diya Krishnan', Department: 'Finance', Region: 'West', Date: '2026-12-05', Quantity: 5, Amount: 4750, Status: 'Rejected' },
    { 'Record ID': '2026000010014505', Name: 'Karthik Varma', Department: 'Academic', Region: 'South', Date: '2026-12-06', Quantity: 15, Amount: 18400, Status: 'Approved' },
    { 'Record ID': '2026000010014506', Name: 'Ananya Das', Department: 'Academic', Region: 'East', Date: '2026-12-07', Quantity: 10, Amount: 12950.25, Status: 'Approved' },
    { 'Record ID': '2026000010014507', Name: 'Vikram Iyer', Department: 'Operations', Region: 'West', Date: '2026-12-08', Quantity: 6, Amount: 6400, Status: 'Pending' },
    { 'Record ID': '2026000010014508', Name: 'Sneha Thomas', Department: 'Finance', Region: 'South', Date: '2026-12-09', Quantity: 18, Amount: 27650, Status: 'Approved' }
  ]
};

// ---------------------------------------------------------------------------
// 3. MULTI-SHEET & HEADER-ROW WORKBOOK PARSER
// ---------------------------------------------------------------------------

const LONG_DIGIT_STRING = /^\d{12,}$/;

const detectHeaderRowIndex = (matrix = []) => {
  const scanLimit = Math.min(matrix.length, 15);
  let bestIdx = 0;
  let bestScore = -1;
  const counts = [];
  for (let r = 0; r < scanLimit; r++) {
    const row = Array.isArray(matrix[r]) ? matrix[r] : [];
    const filled = row.filter((c) => String(c ?? '').trim() !== '');
    counts.push(filled.length);
  }
  const widest = Math.max(0, ...counts);
  if (widest <= 1) return 0;

  // Prefer the first row that fills at least 60% of the widest table row
  for (let r = 0; r < scanLimit; r++) {
    const row = Array.isArray(matrix[r]) ? matrix[r] : [];
    const filled = row.filter((c) => String(c ?? '').trim() !== '');
    if (filled.length < Math.max(2, widest * 0.6)) continue;
    const stringLike = filled.filter((c) => typeof c === 'string' && !/^-?\d+(\.\d+)?$/.test(c.trim())).length;
    const score = filled.length * 2 + stringLike;
    if (score > bestScore) {
      bestScore = score;
      bestIdx = r;
    }
    // If row 0 already looks like a clean header, keep it immediately
    if (r === 0 && filled.length >= widest * 0.75 && stringLike >= filled.length * 0.5) {
      return 0;
    }
  }
  return bestIdx;
};

const workbookToSheets = (wb) => {
  if (!wb || !Array.isArray(wb.SheetNames)) return [];
  const sheets = [];
  for (const name of wb.SheetNames) {
    if (isGuideSheet(name)) continue;
    const ws = wb.Sheets[name];
    if (!ws || !ws['!ref']) continue;
    const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', blankrows: false, raw: false });
    if (!matrix || matrix.length === 0) continue;
    const detectedHeaderRow = detectHeaderRowIndex(matrix);
    const headerRow = matrix[detectedHeaderRow] || [];
    const colCount = matrix.reduce((max, r) => Math.max(max, Array.isArray(r) ? r.length : 0), headerRow.length);
    sheets.push({
      name,
      rawMatrix: matrix,
      detectedHeaderRow,
      rowCount: Math.max(0, matrix.length - detectedHeaderRow - 1),
      colCount
    });
  }
  return sheets;
};

const isZipName = (fileName = '') => /\.zip$/i.test(String(fileName || ''));
const hasSpreadsheetExt = (name = '') => /\.(xlsx|xls|csv|xlsm|tsv|txt|html|htm|xml|xlsb|ods)$/i.test(String(name || ''));

/**
 * Parses a File or binary buffer (Uint8Array / ArrayBuffer) into multi-sheet metadata
 * so users can pick any sheet (or combine all) and override the detected header row.
 */
export const parseWorkbookForStudio = async (input, explicitFileName = '') => {
  const isFileObj = input && typeof input === 'object' && typeof input.arrayBuffer === 'function';
  const fileName = explicitFileName || (isFileObj ? input.name : 'Uploaded_Workbook.xlsx');

  if (isFileObj) {
    const check = validateUploadedFile(input, { allowedExtensions: ALLOWED_EXTENSIONS, maxBytes: MAX_UPLOAD_BYTES });
    if (!check.valid) {
      throw new Error(check.error || 'Unsupported file type.');
    }
  }

  const buffer = isFileObj ? new Uint8Array(await input.arrayBuffer()) : (input instanceof Uint8Array ? input : new Uint8Array(input));
  let sheets = [];

  if (isZipName(fileName)) {
    const zip = await JSZip.loadAsync(buffer);
    const entries = Object.keys(zip.files).filter((n) => {
      const e = zip.files[n];
      if (!n || e.dir || n.includes('__MACOSX') || n.includes('.DS_Store')) return false;
      const base = n.split('/').pop() || '';
      return !base.startsWith('._') && !base.startsWith('.');
    });
    const candidates = entries.filter(hasSpreadsheetExt);
    const targets = candidates.length > 0 ? candidates : entries;

    for (const entryName of targets) {
      try {
        const bytes = await zip.files[entryName].async('uint8array');
        const wb = readWorkbook(bytes, { cellDates: false, dense: true });
        const parsed = workbookToSheets(wb);
        const shortEntry = entryName.split('/').pop().replace(/\.[^.]+$/, '');
        parsed.forEach((s) => {
          sheets.push({
            ...s,
            name: parsed.length > 1 ? `${shortEntry} - ${s.name}` : shortEntry
          });
        });
      } catch {
        // Skip unreadable non-spreadsheet ZIP entries
      }
    }
  } else {
    const wb = readWorkbook(buffer, { cellDates: false, dense: true });
    sheets = workbookToSheets(wb);
  }

  if (sheets.length === 0) {
    throw new Error('No readable data sheets or rows were found in the uploaded file.');
  }

  return { fileName, sheets };
};

/**
 * Extracts sanitized row objects and unique column headers from a parsed sheet at `headerRowIndex`.
 */
export const extractDatasetFromSheet = (sheet, headerRowIndex) => {
  if (!sheet || !Array.isArray(sheet.rawMatrix) || sheet.rawMatrix.length === 0) {
    return { columns: [], rows: [] };
  }
  const hIdx = Math.max(0, Math.min(sheet.rawMatrix.length - 1, Number.isFinite(headerRowIndex) ? headerRowIndex : sheet.detectedHeaderRow || 0));
  const rawHeaders = Array.isArray(sheet.rawMatrix[hIdx]) ? sheet.rawMatrix[hIdx] : [];

  const maxLen = Math.max(
    rawHeaders.length,
    ...sheet.rawMatrix.slice(hIdx + 1, hIdx + 50).map((r) => (Array.isArray(r) ? r.length : 0))
  );

  const used = new Set();
  const columns = [];
  for (let c = 0; c < maxLen; c++) {
    let label = String(rawHeaders[c] ?? '').replace(/[\u00A0\u200B\uFEFF]/g, ' ').trim();
    if (!label) label = `Column_${c + 1}`;
    if (label === '__proto__' || label === 'constructor' || label === 'prototype') {
      label = `Col_${label}`;
    }
    let unique = label;
    let n = 2;
    while (used.has(unique.toLowerCase())) {
      unique = `${label}_${n}`;
      n += 1;
    }
    used.add(unique.toLowerCase());
    columns.push(unique);
  }

  const rows = [];
  for (let r = hIdx + 1; r < sheet.rawMatrix.length; r++) {
    const arr = sheet.rawMatrix[r];
    if (!Array.isArray(arr)) continue;
    let hasValue = false;
    const obj = {};
    for (let c = 0; c < columns.length; c++) {
      let val = arr[c] ?? '';
      if (typeof val === 'string') {
        val = val.replace(/[\u00A0\u200B\uFEFF]/g, ' ').trim();
      }
      if (val !== '' && val !== null && val !== undefined) hasValue = true;
      obj[columns[c]] = val;
    }
    if (hasValue) rows.push(obj);
  }

  return {
    columns,
    rows: sanitizeSpreadsheetRows(rows)
  };
};

/**
 * Combines multiple parsed sheets using a union of columns (preserving sheet order).
 */
export const combineSheetsDatasets = (sheets = [], headerRowOverride = null) => {
  const colOrder = [];
  const colSet = new Set();
  const combinedRows = [];

  for (const sheet of sheets) {
    const hIdx = headerRowOverride !== null && headerRowOverride !== undefined
      ? headerRowOverride
      : sheet.detectedHeaderRow;
    const { columns, rows } = extractDatasetFromSheet(sheet, hIdx);
    columns.forEach((c) => {
      if (!colSet.has(c)) {
        colSet.add(c);
        colOrder.push(c);
      }
    });
    rows.forEach((row) => combinedRows.push(row));
  }

  return {
    columns: colOrder,
    rows: combinedRows
  };
};

// ---------------------------------------------------------------------------
// 4. SMART COLUMN AUTO-DETECTION
// ---------------------------------------------------------------------------

const isLikelyDateString = (s) => {
  if (!s || typeof s !== 'string') return false;
  const trimmed = s.trim();
  if (/^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(trimmed)) return true;
  if (/^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}/.test(trimmed)) return true;
  if (/^\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}$/.test(trimmed)) return true;
  return false;
};

const parseStrictNumber = (val) => {
  if (val === null || val === undefined || val === '') return NaN;
  if (typeof val === 'number') return Number.isFinite(val) ? val : NaN;
  const s = String(val).trim();
  if (!s) return NaN;
  // Never coerce long numeric IDs (12+ digits like PRN / account / reference) into float
  if (LONG_DIGIT_STRING.test(s.replace(/^['+]/, ''))) return NaN;
  // Strip currency symbols and thousands commas
  const cleaned = s.replace(/^[₹$€£]\s*/, '').replace(/,/g, '');
  if (!/^-?\d+(?:\.\d+)?$/.test(cleaned)) return NaN;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : NaN;
};

export const isLongNumericId = (val) => {
  if (val === null || val === undefined) return false;
  const s = String(val).trim();
  return LONG_DIGIT_STRING.test(s);
};

export const createColumnsFromHeaders = (headers = [], sampleRows = [], columnHints = {}, options = {}) => {
  const sampleSlice = sampleRows.slice(0, 50);
  const maxInitialVisible = options.maxInitialVisible !== undefined
    ? options.maxInitialVisible
    : (headers.length > 25 ? 15 : Infinity);

  const generatedCols = headers.map((header, idx) => {
    const hint = columnHints && columnHints[header] ? columnHints[header] : null;
    const nonEmpty = [];
    for (const row of sampleSlice) {
      const v = row?.[header];
      if (v !== null && v !== undefined && String(v).trim() !== '') {
        nonEmpty.push(String(v).trim());
      }
    }

    let format = hint?.format || 'auto';
    let align = hint?.align || 'left';
    let bold = false;
    let summary = hint?.summary || 'none';

    const headerLower = String(header || '').toLowerCase();
    const isIdHeader = /\b(prn|reg|register|seat|id|code|roll|phone|mobile|account|ref|reference|utr|aadhaar|pin|zip|isbn)\b/.test(headerLower);

    if (!hint && nonEmpty.length > 0) {
      const longIds = nonEmpty.filter((s) => LONG_DIGIT_STRING.test(s)).length;
      const dates = nonEmpty.filter(isLikelyDateString).length;
      const nums = nonEmpty.map(parseStrictNumber).filter((n) => Number.isFinite(n));
      const hasDecimals = nums.some((n) => !Number.isInteger(n));

      if (longIds / nonEmpty.length >= 0.5 || (isIdHeader && nums.length > 0 && nonEmpty.every((s) => /^\d+$/.test(s) && s.length >= 8))) {
        format = 'text';
        align = 'center';
        bold = idx === 0;
      } else if (dates / nonEmpty.length >= 0.7) {
        format = 'date_dmy';
        align = 'center';
      } else if (!isIdHeader && nums.length / nonEmpty.length >= 0.8) {
        format = hasDecimals ? 'decimal2' : 'integer';
        align = 'right';
        if (/\b(amount|total|fee|price|cost|salary|revenue|marks|score|qty|quantity|count|paid|due|balance|sum|intake|vacancy|seats)\b/.test(headerLower)) {
          summary = 'sum';
        }
      } else if (isIdHeader && nonEmpty.every((s) => s.length <= 20)) {
        format = 'text';
        align = 'center';
        bold = idx === 0;
      }
    } else if (!hint && isIdHeader) {
      format = 'text';
      align = 'center';
    }

    const avgLen = nonEmpty.length > 0
      ? nonEmpty.reduce((acc, s) => acc + s.length, 0) / nonEmpty.length
      : String(header || '').length;
    const estWidth = Math.round(Math.max(14, Math.min(48, Math.max(String(header || '').length * 1.45, avgLen * 1.45) + 5)));

    return makeDefaultColumn({
      id: `col_${idx}_${String(header || '').replace(/[^a-zA-Z0-9]/g, '').slice(0, 12) || 'f'}`,
      label: header,
      kind: 'field',
      field: header,
      width: estWidth,
      align,
      bold,
      format,
      summary,
      visible: idx < maxInitialVisible
    });
  });

  const tableColumns = [
    makeDefaultColumn({
      id: 'col_slNo',
      label: 'Sl No',
      kind: 'slNo',
      width: 12,
      align: 'center',
      bold: true,
      format: 'integer',
      summary: 'none',
      visible: true
    }),
    ...generatedCols
  ];

  return {
    tableColumns,
    suggestedOrientation: headers.length > 6 ? 'landscape' : 'portrait'
  };
};

// ---------------------------------------------------------------------------
// 5. FORMATTING, CELL RESOLUTION, CONDITIONAL STYLES & TOKENS
// ---------------------------------------------------------------------------

const toTitleCase = (str) =>
  String(str || '').toLowerCase().replace(/\b([a-z])/g, (m) => m.toUpperCase());

export const formatCellValue = (raw, format = 'auto') => {
  if (raw === null || raw === undefined || raw === '') {
    return { raw: '', formatted: '', numericValue: NaN, isNumber: false };
  }

  // Always protect 12+ digit numeric IDs as exact strings
  if (isLongNumericId(raw) && format !== 'upper' && format !== 'title') {
    const text = String(raw).trim();
    return { raw: text, formatted: text, numericValue: NaN, isNumber: false };
  }

  if (format === 'text') {
    const text = String(raw);
    return { raw, formatted: text, numericValue: NaN, isNumber: false };
  }
  if (format === 'upper') {
    return { raw, formatted: String(raw).toUpperCase(), numericValue: NaN, isNumber: false };
  }
  if (format === 'title') {
    return { raw, formatted: toTitleCase(raw), numericValue: NaN, isNumber: false };
  }
  if (format === 'date_dmy') {
    const d = parseFlexibleDate(raw);
    if (d) {
      const dd = String(d.getDate()).padStart(2, '0');
      const mm = String(d.getMonth() + 1).padStart(2, '0');
      const yyyy = d.getFullYear();
      return { raw, formatted: `${dd}/${mm}/${yyyy}`, numericValue: NaN, isNumber: false };
    }
    return { raw, formatted: String(raw), numericValue: NaN, isNumber: false };
  }

  const num = parseStrictNumber(raw);
  if (format === 'integer') {
    if (Number.isFinite(num)) {
      return { raw, formatted: Math.round(num).toLocaleString('en-IN'), numericValue: Math.round(num), isNumber: true };
    }
    return { raw, formatted: String(raw), numericValue: NaN, isNumber: false };
  }
  if (format === 'decimal2') {
    if (Number.isFinite(num)) {
      return {
        raw,
        formatted: num.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
        numericValue: num,
        isNumber: true
      };
    }
    return { raw, formatted: String(raw), numericValue: NaN, isNumber: false };
  }
  if (format === 'currency_inr') {
    if (Number.isFinite(num)) {
      return {
        raw,
        formatted: `₹${num.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`,
        numericValue: num,
        isNumber: true
      };
    }
    return { raw, formatted: String(raw), numericValue: NaN, isNumber: false };
  }
  if (format === 'currency_usd') {
    if (Number.isFinite(num)) {
      return {
        raw,
        formatted: `$${num.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`,
        numericValue: num,
        isNumber: true
      };
    }
    return { raw, formatted: String(raw), numericValue: NaN, isNumber: false };
  }
  if (format === 'percent') {
    if (Number.isFinite(num)) {
      return {
        raw,
        formatted: `${(num * 100).toFixed(2)}%`,
        numericValue: num,
        isNumber: true
      };
    }
    return { raw, formatted: String(raw), numericValue: NaN, isNumber: false };
  }

  // 'auto'
  if (Number.isFinite(num) && typeof raw === 'number') {
    return { raw, formatted: String(raw), numericValue: num, isNumber: true };
  }
  if (Number.isFinite(num) && /^-?\d+(?:\.\d+)?$/.test(String(raw).trim())) {
    return { raw, formatted: String(raw).trim(), numericValue: num, isNumber: true };
  }
  return { raw, formatted: String(raw), numericValue: NaN, isNumber: false };
};

export const resolveCellValue = (row = {}, colDef = {}, rowIndex = 0) => {
  const kind = colDef.kind || (colDef.field === 'slNo' ? 'slNo' : colDef.field === 'blank' ? 'blank' : 'field');

  if (kind === 'slNo') {
    return { raw: rowIndex + 1, formatted: String(rowIndex + 1), numericValue: rowIndex + 1, isNumber: true };
  }
  if (kind === 'blank') {
    return { raw: '', formatted: '', numericValue: NaN, isNumber: false };
  }
  if (kind === 'static') {
    const val = String(colDef.staticText ?? '');
    return { raw: val, formatted: val, numericValue: NaN, isNumber: false };
  }
  if (kind === 'combine') {
    const sep = colDef.separator !== undefined ? colDef.separator : ' - ';
    const cols = Array.isArray(colDef.combineCols) ? colDef.combineCols.filter(Boolean) : [];
    const parts = cols.map((c) => String(row[c] ?? '').trim()).filter(Boolean);
    const joined = parts.length > 0 ? `${colDef.prefix || ''}${parts.join(sep)}${colDef.suffix || ''}` : '';
    return formatCellValue(joined, colDef.format || 'auto');
  }
  if (kind === 'formula') {
    const a = parseStrictNumber(row[colDef.colA]);
    const bFromCol = colDef.colB ? parseStrictNumber(row[colDef.colB]) : NaN;
    const bFromConst = colDef.constantVal !== '' && colDef.constantVal !== undefined ? Number(colDef.constantVal) : NaN;
    const b = Number.isFinite(bFromCol) ? bFromCol : bFromConst;
    if (!Number.isFinite(a) && colDef.formulaOp !== 'PERCENT') {
      return { raw: '', formatted: '', numericValue: NaN, isNumber: false };
    }
    const left = Number.isFinite(a) ? a : 0;
    const right = Number.isFinite(b) ? b : 0;
    let res;
    switch (colDef.formulaOp) {
      case 'SUBTRACT':
        res = left - right;
        break;
      case 'MULTIPLY':
        res = left * right;
        break;
      case 'DIVIDE':
        res = right !== 0 ? left / right : 0;
        break;
      case 'PERCENT':
        res = right !== 0 ? left / right : 0;
        break;
      case 'ADD':
      default:
        res = left + right;
        break;
    }
    const rounded = Math.round(res * 10000) / 10000;
    const effectiveFormat = colDef.formulaOp === 'PERCENT' && (!colDef.format || colDef.format === 'auto')
      ? 'percent'
      : (colDef.format || 'auto');
    return formatCellValue(rounded, effectiveFormat);
  }
  if (kind === 'date_part') {
    const rawVal = row[colDef.field];
    if (!rawVal) return { raw: '', formatted: '', numericValue: NaN, isNumber: false };
    const d = parseFlexibleDate(rawVal);
    if (!d) return formatCellValue(rawVal, colDef.format || 'auto');
    let out;
    if (colDef.datePart === 'day_of_week') {
      out = d.toLocaleDateString('en-US', { weekday: 'long' });
    } else if (colDef.datePart === 'day_of_month') {
      out = String(d.getDate()).padStart(2, '0');
    } else if (colDef.datePart === 'month') {
      out = d.toLocaleDateString('en-US', { month: 'long' });
    } else if (colDef.datePart === 'year') {
      out = String(d.getFullYear());
    } else {
      out = `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
    }
    return formatCellValue(out, colDef.format || 'auto');
  }

  // Default: 'field'
  const raw = row[colDef.field] !== undefined ? row[colDef.field] : (row[colDef.label] ?? '');
  return formatCellValue(raw, colDef.format || 'auto');
};

export const evaluateConditionalRules = (cellResult, colDef, rules = []) => {
  if (!Array.isArray(rules) || rules.length === 0) return null;
  const textVal = String(cellResult?.formatted ?? cellResult?.raw ?? '').trim().toLowerCase();
  const numVal = Number.isFinite(cellResult?.numericValue) ? cellResult.numericValue : parseStrictNumber(cellResult?.raw);

  for (const rule of rules) {
    if (!rule || rule.enabled === false) continue;
    if (rule.colId && rule.colId !== '*' && rule.colId !== colDef.id && rule.colId !== colDef.field) continue;

    const target = String(rule.val ?? '').trim().toLowerCase();
    const targetNum = Number(rule.val);
    let matched;

    switch (rule.op) {
      case 'equals':
        matched = textVal === target;
        break;
      case 'not_equals':
        matched = textVal !== target;
        break;
      case 'contains':
        matched = target !== '' && textVal.includes(target);
        break;
      case 'gt':
        matched = Number.isFinite(numVal) && Number.isFinite(targetNum) && numVal > targetNum;
        break;
      case 'gte':
        matched = Number.isFinite(numVal) && Number.isFinite(targetNum) && numVal >= targetNum;
        break;
      case 'lt':
        matched = Number.isFinite(numVal) && Number.isFinite(targetNum) && numVal < targetNum;
        break;
      case 'lte':
        matched = Number.isFinite(numVal) && Number.isFinite(targetNum) && numVal <= targetNum;
        break;
      case 'is_blank':
        matched = textVal === '';
        break;
      default:
        matched = false;
    }

    if (matched) {
      const preset = CONDITIONAL_STYLE_PRESETS[rule.preset] || CONDITIONAL_STYLE_PRESETS.amber;
      return { id: preset.id, bg: preset.bg, color: preset.color, bold: preset.bold };
    }
  }
  return null;
};

export const computeSummaryRow = (rows = [], visibleCols = []) => {
  const hasSummaryRow = visibleCols.some((c) => c.summary && c.summary !== 'none');
  if (!hasSummaryRow) {
    return { hasSummaryRow: false, cells: visibleCols.map(() => ({ agg: 'none', value: null, formatted: '' })) };
  }

  let labeledTotal = false;
  const cells = visibleCols.map((col) => {
    const agg = col.summary || 'none';
    if (agg === 'none') {
      if (!labeledTotal && (col.kind === 'slNo' || col.kind === 'field' || col.kind === 'combine')) {
        labeledTotal = true;
        return { agg: 'label', value: 'TOTAL', formatted: 'TOTAL' };
      }
      return { agg: 'none', value: null, formatted: '' };
    }

    const resolved = rows.map((r, idx) => resolveCellValue(r, col, idx));
    if (agg === 'count') {
      const cnt = resolved.filter((x) => String(x.formatted ?? '').trim() !== '').length;
      return { agg, value: cnt, formatted: cnt.toLocaleString('en-IN') };
    }

    const nums = resolved.map((x) => (Number.isFinite(x.numericValue) ? x.numericValue : parseStrictNumber(x.raw))).filter(Number.isFinite);
    if (nums.length === 0) return { agg, value: 0, formatted: '0' };

    let val = 0;
    if (agg === 'sum') val = nums.reduce((a, b) => a + b, 0);
    else if (agg === 'avg') val = nums.reduce((a, b) => a + b, 0) / nums.length;
    else if (agg === 'min') val = Math.min(...nums);
    else if (agg === 'max') val = Math.max(...nums);

    const rounded = Math.round(val * 100) / 100;
    let fmt = col.format || 'auto';
    if (fmt === 'auto' || fmt === 'text' || fmt === 'upper' || fmt === 'title' || fmt === 'date_dmy') {
      fmt = Number.isInteger(rounded) && agg !== 'avg' ? 'integer' : 'decimal2';
    }
    const formatted = formatCellValue(rounded, fmt).formatted;
    const prefix = agg === 'avg' ? 'Avg: ' : agg === 'min' ? 'Min: ' : agg === 'max' ? 'Max: ' : '';
    return { agg, value: rounded, formatted: `${prefix}${formatted}` };
  });

  return { hasSummaryRow: true, cells };
};

export const computeKpiItems = (rows = [], groupKeys = [], config = {}, visibleCols = []) => {
  const custom = Array.isArray(config.kpiCards?.items) ? config.kpiCards.items.filter((k) => k && k.label) : [];
  if (custom.length > 0) {
    return custom.slice(0, 6).map((item) => {
      const agg = item.agg || 'count';
      if (agg === 'count') {
        const cnt = item.col
          ? rows.filter((r) => String(r[item.col] ?? '').trim() !== '').length
          : rows.length;
        return { id: item.id, label: item.label, formatted: cnt.toLocaleString('en-IN') };
      }
      if (agg === 'unique') {
        const set = new Set(rows.map((r) => String(r[item.col] ?? '').trim()).filter(Boolean));
        return { id: item.id, label: item.label, formatted: set.size.toLocaleString('en-IN') };
      }
      const nums = rows.map((r) => parseStrictNumber(r[item.col])).filter(Number.isFinite);
      let val = 0;
      if (nums.length > 0) {
        if (agg === 'sum') val = nums.reduce((a, b) => a + b, 0);
        else if (agg === 'avg') val = nums.reduce((a, b) => a + b, 0) / nums.length;
        else if (agg === 'min') val = Math.min(...nums);
        else if (agg === 'max') val = Math.max(...nums);
      }
      const fmt = item.format || (Number.isInteger(val) ? 'integer' : 'decimal2');
      return { id: item.id, label: item.label, formatted: formatCellValue(Math.round(val * 100) / 100, fmt).formatted };
    });
  }

  // Auto-generated KPI cards (Total Records, Groups if grouped, up to 2 summed numeric columns)
  const items = [{ id: 'kpi_rows', label: 'Total Records', formatted: rows.length.toLocaleString('en-IN') }];
  if (config.groupBy && config.groupBy !== 'none') {
    items.push({ id: 'kpi_groups', label: `${config.groupBy} Groups`, formatted: groupKeys.length.toLocaleString('en-IN') });
  }
  const sumCols = visibleCols.filter((c) => c.summary === 'sum' || c.format === 'currency_inr' || c.format === 'currency_usd').slice(0, 4 - items.length);
  for (const col of sumCols) {
    const nums = rows.map((r, i) => resolveCellValue(r, col, i)).map((x) => x.numericValue).filter(Number.isFinite);
    if (nums.length === 0) continue;
    const total = Math.round(nums.reduce((a, b) => a + b, 0) * 100) / 100;
    const fmt = (col.format === 'currency_inr' || col.format === 'currency_usd' || col.format === 'integer' || col.format === 'decimal2')
      ? col.format
      : (Number.isInteger(total) ? 'integer' : 'decimal2');
    items.push({
      id: `kpi_${col.id}`,
      label: `Total ${col.label}`,
      formatted: formatCellValue(total, fmt).formatted
    });
  }
  return items.slice(0, 4);
};

export const resolveTokens = (text = '', ctx = {}) => {
  const now = new Date();
  const dateStr = ctx.date || now.toLocaleDateString('en-GB');
  const timeStr = ctx.time || now.toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' });
  return String(text ?? '')
    .replace(/\{\{\s*group\s*\}\}/gi, String(ctx.group ?? 'All Records'))
    .replace(/\{\{\s*count\s*\}\}/gi, String(ctx.count ?? 0))
    .replace(/\{\{\s*total_rows\s*\}\}/gi, String(ctx.totalRows ?? ctx.count ?? 0))
    .replace(/\{\{\s*date\s*\}\}/gi, dateStr)
    .replace(/\{\{\s*time\s*\}\}/gi, timeStr)
    .replace(/\{\{\s*sheet\s*\}\}/gi, String(ctx.sheet ?? ''))
    .replace(/\{\{\s*title\s*\}\}/gi, String(ctx.title ?? ''));
};

// ---------------------------------------------------------------------------
// 6. DATA PIPELINE: FILTER -> DEDUPE -> PIVOT -> SORT -> GROUP
// ---------------------------------------------------------------------------

const matchesFilter = (row, filter) => {
  if (!filter || filter.enabled === false || !filter.col) return true;
  const raw = row[filter.col] ?? '';
  const text = String(raw).trim().toLowerCase();
  const target = String(filter.val ?? '').trim().toLowerCase();

  if (filter.op === 'is_blank') return text === '';
  if (filter.op === 'not_blank') return text !== '';
  if (filter.op === 'equals') return text === target;
  if (filter.op === 'not_equals') return text !== target;
  if (filter.op === 'contains') return text.includes(target);
  if (filter.op === 'not_contains') return !text.includes(target);
  if (filter.op === 'starts_with') return text.startsWith(target);
  if (filter.op === 'ends_with') return text.endsWith(target);

  const nVal = parseStrictNumber(raw);
  const nTarget = parseStrictNumber(filter.val);
  if (filter.op === 'gt') return Number.isFinite(nVal) && Number.isFinite(nTarget) && nVal > nTarget;
  if (filter.op === 'gte') return Number.isFinite(nVal) && Number.isFinite(nTarget) && nVal >= nTarget;
  if (filter.op === 'lt') return Number.isFinite(nVal) && Number.isFinite(nTarget) && nVal < nTarget;
  if (filter.op === 'lte') return Number.isFinite(nVal) && Number.isFinite(nTarget) && nVal <= nTarget;
  if (filter.op === 'between') {
    const nMax = parseStrictNumber(filter.val2);
    if (!Number.isFinite(nVal)) return false;
    if (Number.isFinite(nTarget) && nVal < nTarget) return false;
    if (Number.isFinite(nMax) && nVal > nMax) return false;
    return true;
  }
  return true;
};

const compareValues = (aRaw, bRaw) => {
  const aNum = parseStrictNumber(aRaw);
  const bNum = parseStrictNumber(bRaw);
  if (Number.isFinite(aNum) && Number.isFinite(bNum)) return aNum - bNum;

  const aStr = String(aRaw ?? '').trim();
  const bStr = String(bRaw ?? '').trim();
  if (isLikelyDateString(aStr) && isLikelyDateString(bStr)) {
    const da = parseFlexibleDate(aStr);
    const db = parseFlexibleDate(bStr);
    if (da && db) return da.getTime() - db.getTime();
  }
  return aStr.localeCompare(bStr, undefined, { numeric: true, sensitivity: 'base' });
};

export const applyStudioPipeline = (rawRows = [], rawColumns = [], config = {}, runtimeCtx = {}) => {
  const totalSourceRows = rawRows.length;

  // Step A: Derived / Classification Fields (fast no-op when empty or pre-computed by Pack runner)
  let rows = rawRows;
  let effectiveColumns = [...rawColumns];
  if (!runtimeCtx.skipDerivedFields && Array.isArray(config.derivedFields) && config.derivedFields.length > 0) {
    const derived = applyDerivedFields(rows, effectiveColumns, config.derivedFields);
    rows = derived.rows;
    effectiveColumns = derived.columns;
  }

  // Step B: Row Filters
  const activeFilters = (config.filters || []).filter((f) => f && f.enabled !== false && f.col);
  rows = activeFilters.length === 0
    ? (rows === rawRows ? [...rows] : rows)
    : rows.filter((row) => {
        if (config.filterMode === 'OR') return activeFilters.some((f) => matchesFilter(row, f));
        return activeFilters.every((f) => matchesFilter(row, f));
      });

  // Step C: Deduplicate
  let duplicatesRemoved = 0;
  if (config.dedupeBy) {
    const beforeCount = rows.length;
    const seen = new Set();
    rows = rows.filter((row) => {
      const key = config.dedupeBy === '__ROW__'
        ? JSON.stringify(effectiveColumns.map((c) => row[c] ?? ''))
        : String(row[config.dedupeBy] ?? '').trim().toLowerCase();
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
    duplicatesRemoved = beforeCount - rows.length;
  }

  let columnHints = {};
  let lookupMatchStats = null;
  const runtimeLookupRows = Array.isArray(runtimeCtx.lookupRows) ? runtimeCtx.lookupRows : [];

  // Step C2: Optional Pre-Pivot Lookup Join
  if (config.lookupJoin?.enabled && config.lookupJoin.joinStage === 'before_pivot') {
    const joined = applyLookupJoin(rows, effectiveColumns, config.lookupJoin, runtimeLookupRows);
    rows = joined.rows;
    effectiveColumns = joined.columns;
    columnHints = { ...columnHints, ...(joined.columnHints || {}) };
    lookupMatchStats = joined.matchStats;
  }

  // Step D: Pivot / Summary / 2D Cross-Tab Matrix Mode
  const hasPivotRows = Boolean(
    config.pivot?.enabled && (
      (Array.isArray(config.pivot.rowCols) && config.pivot.rowCols.filter(Boolean).length > 0) ||
      Boolean(config.pivot.groupCol)
    )
  );
  if (hasPivotRows) {
    const pivoted = applyAdvancedPivot(rows, effectiveColumns, config.pivot);
    rows = pivoted.rows;
    effectiveColumns = pivoted.columns;
    columnHints = { ...columnHints, ...(pivoted.columnHints || {}) };
  }

  // Step E: Default Post-Pivot Lookup Join & Variance Metrics
  if (config.lookupJoin?.enabled && config.lookupJoin.joinStage !== 'before_pivot') {
    const joined = applyLookupJoin(rows, effectiveColumns, config.lookupJoin, runtimeLookupRows);
    rows = joined.rows;
    effectiveColumns = joined.columns;
    columnHints = { ...columnHints, ...(joined.columnHints || {}) };
    lookupMatchStats = joined.matchStats;
  }

  // Step F: Multi-column Sort
  const activeSorts = (config.sortBy || []).filter((s) => s && s.col);
  if (activeSorts.length > 0) {
    rows = [...rows].sort((a, b) => {
      for (const s of activeSorts) {
        const cmp = compareValues(a[s.col], b[s.col]);
        if (cmp !== 0) return s.dir === 'desc' ? -cmp : cmp;
      }
      return 0;
    });
  }

  // Step G: Grouping
  const groupCol = config.groupBy && config.groupBy !== 'none' && (!hasPivotRows || effectiveColumns.includes(config.groupBy))
    ? config.groupBy
    : 'none';

  if (groupCol === 'none') {
    return {
      groups: { 'All Records': rows },
      groupKeys: ['All Records'],
      totalFilteredRows: rows.length,
      totalSourceRows,
      duplicatesRemoved,
      effectiveColumns,
      flatRows: rows,
      groupCol: 'none',
      columnHints,
      lookupMatchStats
    };
  }

  const groups = {};
  rows.forEach((row) => {
    const key = String(row[groupCol] ?? '').trim() || 'Unassigned';
    if (!groups[key]) groups[key] = [];
    groups[key].push(row);
  });

  const groupKeys = Object.keys(groups);
  if (config.groupSort === 'desc') {
    groupKeys.sort((a, b) => compareValues(b, a));
  } else if (config.groupSort === 'count_desc') {
    groupKeys.sort((a, b) => groups[b].length - groups[a].length || compareValues(a, b));
  } else {
    groupKeys.sort((a, b) => compareValues(a, b));
  }

  return {
    groups,
    groupKeys,
    totalFilteredRows: rows.length,
    totalSourceRows,
    duplicatesRemoved,
    effectiveColumns,
    flatRows: rows,
    groupCol,
    columnHints,
    lookupMatchStats
  };
};

// ---------------------------------------------------------------------------
// 7. PDF AUTO-FIT WIDTH CALCULATOR
// ---------------------------------------------------------------------------

/**
 * Scales visible column widths proportionally so the sum strictly fits within
 * `printableWidthMm` (never overflowing or clipping right-hand columns).
 */
export const computePdfColumnWidths = (visibleCols = [], printableWidthMm = 182, autoFit = true) => {
  if (!visibleCols.length) return [];
  const rawWidths = visibleCols.map((c) => Math.max(8, Number(c.width) || 24));
  const rawSum = rawWidths.reduce((a, b) => a + b, 0);

  if (!autoFit || rawSum <= printableWidthMm) {
    if (!autoFit) return rawWidths;
    // Gently scale up to fill page width cleanly when under-utilized
    const scale = printableWidthMm / rawSum;
    return rawWidths.map((w) => Math.round(w * scale * 100) / 100);
  }

  const mins = visibleCols.map((c) => (c.kind === 'slNo' ? 9 : 13));
  const minSum = mins.reduce((a, b) => a + b, 0);
  if (minSum >= printableWidthMm) {
    // Ultra-wide table: share printable width proportionally with tiny uniform floor
    const factor = printableWidthMm / rawSum;
    return rawWidths.map((w) => Math.max(5, Math.floor(w * factor * 100) / 100));
  }

  const extraPool = printableWidthMm - minSum;
  const excessWeights = rawWidths.map((w, i) => Math.max(0.5, w - mins[i]));
  const excessTotal = excessWeights.reduce((a, b) => a + b, 0);

  const result = mins.map((m, i) => Math.floor((m + (excessWeights[i] / excessTotal) * extraPool) * 100) / 100);
  const diff = Math.round((printableWidthMm - result.reduce((a, b) => a + b, 0)) * 100) / 100;
  if (result.length > 0 && Math.abs(diff) > 0) {
    result[result.length - 1] = Math.max(5, Math.round((result[result.length - 1] + diff) * 100) / 100);
  }
  return result;
};

// ---------------------------------------------------------------------------
// 8. LEGACY TEMPLATE & PIPELINE MIGRATION
// ---------------------------------------------------------------------------

export const migrateLegacyTemplate = (raw) => {
  if (!raw || typeof raw !== 'object') return cloneTemplate(DEFAULT_STUDIO_TEMPLATE);
  const src = raw.config || raw.layout_data?.config || raw.layout_data || raw;

  const base = cloneTemplate(DEFAULT_STUDIO_TEMPLATE);
  const tableColumns = Array.isArray(src.tableColumns) && src.tableColumns.length > 0
    ? src.tableColumns.map((col, idx) => {
        const legacyField = col.field || '';
        const kind = col.kind || (legacyField === 'slNo' ? 'slNo' : legacyField === 'blank' ? 'blank' : 'field');
        return makeDefaultColumn({
          ...col,
          id: col.id || `col_m_${idx}`,
          kind,
          visible: col.visible !== false
        });
      })
    : base.tableColumns;

  const theme = src.tableTheme || {};
  const preset = theme.preset && REPORT_THEME_PRESETS[theme.preset]
    ? REPORT_THEME_PRESETS[theme.preset]
    : REPORT_THEME_PRESETS.executive;

  return {
    ...base,
    ...src,
    pageSize: PAGE_SIZES_MM[src.pageSize] ? src.pageSize : 'A4',
    orientation: src.orientation === 'landscape' ? 'landscape' : 'portrait',
    margins: MARGIN_PRESETS_MM[src.margins] ? src.margins : 'normal',
    autoFitColumns: src.autoFitColumns !== false,
    logo: { ...base.logo, ...(src.logo || {}) },
    secondaryLogo: { ...base.secondaryLogo, ...(src.secondaryLogo || {}) },
    headerStyle: ['accent_line', 'double_rule', 'banner_box', 'none'].includes(src.headerStyle)
      ? src.headerStyle
      : (src.showHeaderDivider === false ? 'none' : 'accent_line'),
    metaFields: {
      ...base.metaFields,
      ...(src.metaFields || {}),
      items: Array.isArray(src.metaFields?.items) ? src.metaFields.items : base.metaFields.items
    },
    narrative: { ...base.narrative, ...(src.narrative || {}) },
    watermark: { ...base.watermark, ...(src.watermark || {}) },
    headersList: Array.isArray(src.headersList) && src.headersList.length > 0 ? src.headersList : base.headersList,
    tableColumns,
    tableTheme: {
      ...preset,
      ...theme,
      preset: theme.preset || 'executive',
      borderStyle: theme.borderStyle || 'grid',
      density: DENSITY_OPTIONS[theme.density] ? theme.density : 'normal'
    },
    filters: Array.isArray(src.filters) ? src.filters : [],
    filterMode: src.filterMode === 'OR' ? 'OR' : 'AND',
    sortBy: Array.isArray(src.sortBy) ? src.sortBy : [],
    derivedFields: Array.isArray(src.derivedFields) ? src.derivedFields : [],
    pivot: {
      ...base.pivot,
      ...(src.pivot || {}),
      rowCols: Array.isArray(src.pivot?.rowCols) && src.pivot.rowCols.length > 0
        ? src.pivot.rowCols
        : (src.pivot?.groupCol ? [src.pivot.groupCol] : []),
      colPivotFields: Array.isArray(src.pivot?.colPivotFields) ? src.pivot.colPivotFields : [],
      metrics: Array.isArray(src.pivot?.metrics) ? src.pivot.metrics : []
    },
    lookupJoin: {
      ...base.lookupJoin,
      ...(src.lookupJoin || {}),
      keyMappings: Array.isArray(src.lookupJoin?.keyMappings) ? src.lookupJoin.keyMappings : [],
      bringCols: Array.isArray(src.lookupJoin?.bringCols) ? src.lookupJoin.bringCols : [],
      varianceMetrics: Array.isArray(src.lookupJoin?.varianceMetrics) ? src.lookupJoin.varianceMetrics : [],
      inlineRows: Array.isArray(src.lookupJoin?.inlineRows) ? src.lookupJoin.inlineRows : [],
      inlineColumns: Array.isArray(src.lookupJoin?.inlineColumns) ? src.lookupJoin.inlineColumns : []
    },
    sections: Array.isArray(src.sections) ? src.sections : [],
    kpiCards: { ...base.kpiCards, ...(src.kpiCards || {}) },
    conditionalRules: Array.isArray(src.conditionalRules) ? src.conditionalRules : [],
    footer: { ...base.footer, ...(src.footer || {}) },
    signatures: { ...base.signatures, ...(src.signatures || {}) }
  };
};

export const migrateLegacyPipelineConfig = (legacyConfig) => {
  const base = cloneTemplate(DEFAULT_STUDIO_TEMPLATE);
  const steps = legacyConfig?.config_data?.pipeline || legacyConfig?.pipeline || [];
  const legacyFilters = legacyConfig?.config_data?.filters || [];

  const filters = [];
  const extraColumns = [];

  for (const step of [...legacyFilters.map((f) => ({ ...f, type: 'filter' })), ...steps]) {
    if (!step) continue;
    if (step.type === 'filter' && step.col) {
      let op = step.op || 'equals';
      if (op === 'greater') op = 'gt';
      if (op === 'less') op = 'lt';
      if (step.action === 'exclude') {
        if (op === 'equals') op = 'not_equals';
        else if (op === 'contains') op = 'not_contains';
      }
      filters.push({
        id: `flt_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        col: step.col,
        op,
        val: step.val ?? '',
        val2: '',
        enabled: true
      });
    } else if (step.type === 'combine' && Array.isArray(step.cols)) {
      extraColumns.push(makeDefaultColumn({
        id: `col_cmb_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        label: step.newName || 'Combined',
        kind: 'combine',
        combineCols: step.cols.filter(Boolean),
        separator: step.separator !== undefined ? step.separator : ' - ',
        prefix: step.prefix || '',
        suffix: step.suffix || '',
        width: 40
      }));
    } else if (step.type === 'calc' && ['ADD', 'SUBTRACT', 'MULTIPLY', 'DIVIDE'].includes(step.op)) {
      extraColumns.push(makeDefaultColumn({
        id: `col_frm_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        label: step.newColName || 'Calculated',
        kind: 'formula',
        formulaOp: step.op,
        colA: step.targetCol || '',
        colB: step.secondCol || '',
        constantVal: step.constantVal ?? '',
        align: 'right',
        format: 'decimal2',
        summary: 'sum',
        width: 24
      }));
    } else if (step.type === 'extract_date' && step.col) {
      extraColumns.push(makeDefaultColumn({
        id: `col_dt_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        label: step.newName || 'Date Part',
        kind: 'date_part',
        field: step.col,
        datePart: step.part || 'formatted_date',
        align: 'center',
        width: 26
      }));
    }
  }

  return {
    ...base,
    filters,
    tableColumns: [...base.tableColumns, ...extraColumns]
  };
};

// ---------------------------------------------------------------------------
// 9. RICH DATA EDITING & NARRATIVE HELPERS
// ---------------------------------------------------------------------------

/**
 * Pure Find & Replace across one column or all columns (never mutates input rows).
 */
export const applyFindAndReplace = (rows = [], columns = [], options = {}) => {
  const {
    find = '',
    replace = '',
    targetCol = '__ALL__',
    matchCase = false,
    wholeCell = false
  } = options;

  const findStr = String(find ?? '');
  if (!findStr) return { rows: [...rows], replacedCount: 0 };

  const targetCols = targetCol === '__ALL__' || !targetCol
    ? columns
    : (columns.includes(targetCol) ? [targetCol] : [targetCol]);

  const needle = matchCase ? findStr : findStr.toLowerCase();
  const escaped = findStr.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const replaceRe = new RegExp(escaped, matchCase ? 'g' : 'gi');
  let replacedCount = 0;

  const nextRows = rows.map((row) => {
    let rowChanged = false;
    const copy = { ...row };
    for (const col of targetCols) {
      if (row[col] === undefined || row[col] === null) continue;
      const orig = String(row[col]);
      if (wholeCell) {
        const cmp = matchCase ? orig : orig.toLowerCase();
        if (cmp === needle) {
          copy[col] = replace;
          replacedCount += 1;
          rowChanged = true;
        }
      } else {
        const matches = orig.match(replaceRe);
        if (matches && matches.length > 0) {
          copy[col] = orig.replace(replaceRe, () => String(replace));
          replacedCount += matches.length;
          rowChanged = true;
        }
      }
    }
    return rowChanged ? copy : row;
  });

  return { rows: nextRows, replacedCount };
};

/**
 * Applies a bulk cleanup transform to one column or all columns.
 * Supported actions: 'trim' | 'upper' | 'lower' | 'title' | 'fill_blank'.
 */
export const applyBulkColumnTransform = (rows = [], columns = [], targetCol = '__ALL__', action = 'trim', fillValue = '') => {
  const targetCols = targetCol === '__ALL__' || !targetCol ? columns : [targetCol];
  let changedCount = 0;

  const nextRows = rows.map((row) => {
    let rowChanged = false;
    const copy = { ...row };
    for (const col of targetCols) {
      const hasKey = Object.prototype.hasOwnProperty.call(row, col);
      const origVal = row[col];
      const str = origVal === null || origVal === undefined ? '' : String(origVal);

      let nextVal = origVal;
      if (action === 'trim' && hasKey) {
        const cleaned = str.replace(/\s+/g, ' ').trim();
        if (cleaned !== str) nextVal = cleaned;
      } else if (action === 'upper' && hasKey && str !== '') {
        if (!isLongNumericId(str)) {
          const cleaned = str.toUpperCase();
          if (cleaned !== str) nextVal = cleaned;
        }
      } else if (action === 'lower' && hasKey && str !== '') {
        if (!isLongNumericId(str)) {
          const cleaned = str.toLowerCase();
          if (cleaned !== str) nextVal = cleaned;
        }
      } else if (action === 'title' && hasKey && str !== '') {
        if (!isLongNumericId(str)) {
          const cleaned = toTitleCase(str);
          if (cleaned !== str) nextVal = cleaned;
        }
      } else if (action === 'fill_blank') {
        if (str.trim() === '') {
          nextVal = fillValue;
        }
      }

      if (nextVal !== origVal) {
        copy[col] = nextVal;
        changedCount += 1;
        rowChanged = true;
      }
    }
    return rowChanged ? copy : row;
  });

  return { rows: nextRows, changedCount };
};

const parseInlineRuns = (text = '') => {
  const runs = [];
  const re = /(\*\*[^*]+\*\*|\*[^*]+\*)/g;
  let lastIdx = 0;
  let match;
  while ((match = re.exec(text)) !== null) {
    if (match.index > lastIdx) {
      runs.push({ text: text.slice(lastIdx, match.index), bold: false, italic: false });
    }
    const token = match[0];
    if (token.startsWith('**') && token.endsWith('**')) {
      runs.push({ text: token.slice(2, -2), bold: true, italic: false });
    } else {
      runs.push({ text: token.slice(1, -1), bold: false, italic: true });
    }
    lastIdx = match.index + token.length;
  }
  if (lastIdx < text.length) {
    runs.push({ text: text.slice(lastIdx), bold: false, italic: false });
  }
  return runs.length > 0 ? runs : [{ text: '', bold: false, italic: false }];
};

/**
 * Parses lightweight rich narrative text into headings, bullets, and paragraphs
 * with inline **bold** and *italic* runs for Preview, PDF, and Excel exports.
 */
export const parseRichTextBlocks = (text = '') => {
  const lines = String(text ?? '').split(/\r?\n/);
  const blocks = [];

  for (const rawLine of lines) {
    const trimmed = rawLine.trim();
    if (!trimmed) continue;

    let type = 'paragraph';
    let body = trimmed;
    if (/^#{1,2}\s+/.test(trimmed)) {
      type = 'heading';
      body = trimmed.replace(/^#{1,2}\s+/, '');
    } else if (/^[-•*]\s+/.test(trimmed)) {
      type = 'bullet';
      body = trimmed.replace(/^[-•*]\s+/, '');
    }

    const runs = parseInlineRuns(body);
    const plainText = runs.map((r) => r.text).join('');
    blocks.push({ type, raw: trimmed, plainText, runs });
  }

  return blocks;
};
