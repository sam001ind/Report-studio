import {
  FileDown,
  FileStack,
  LayoutTemplate,
  TableProperties,
  CalendarDays,
  FileText,
  CalendarRange,
  GitCompare,
  Link as LinkIcon,
  Sparkles,
  Database,
  BookOpen,
  Building2,
  Calculator,
  CreditCard,
  Mail,
  SlidersHorizontal,
  ShieldCheck,
  TrendingUp,
  GraduationCap,
  Ticket
} from 'lucide-react';
import { DEFAULT_CATEGORY_LIST, hexToTintRgba } from '../utils/categoryConfig.js';

export const CATEGORIES = [
  { id: 'all', label: 'All Modules' },
  ...DEFAULT_CATEGORY_LIST.map(({ id, label }) => ({ id, label }))
];

export const CATEGORY_META = Object.fromEntries(
  DEFAULT_CATEGORY_LIST.map(({ id, label, accent }) => [
    id,
    { label, accent, tint: hexToTintRgba(accent, 0.12) }
  ])
);

export const TOOL_CATALOG = [
  {
    key: 'studio',
    route: '/studio',
    requiredPermission: 'can_access_studio',
    category: 'utilities',
    title: 'Report Template Studio',
    description: 'Upload any Excel, CSV, or ZIP workbook and build publication-grade PDF and styled Excel reports with filtering, grouping, pivots, formulas, KPI cards, and reusable templates.',
    icon: LayoutTemplate,
    guideKey: 'studio',
    keywords: 'report template studio excel pdf maker builder pivot grouping formulas styling'
  },
  {
    key: 'revaluation',
    route: '/revaluation',
    requiredPermission: 'can_access_studio',
    category: 'exams',
    title: 'Revaluation',
    description: 'Merge multiple application reports with result sheets or even-sem camp reports, ADES Register numbers, and B_Faculty directories.',
    icon: TableProperties,
    guideKey: 'revaluation',
    keywords: 'odd even camp revaluation ades register faculty'
  },
  {
    key: 'splitter',
    route: '/splitter',
    requiredPermission: 'can_access_studio',
    category: 'finance',
    title: 'Excel Lot Splitter',
    description: 'Split a large Excel worksheet into smaller lots/chunks and download them bundled in a ZIP archive.',
    icon: FileDown,
    guideKey: 'splitter',
    keywords: 'split batch chunks zip excel'
  },
  {
    key: 'merger',
    route: '/merger',
    requiredPermission: 'can_access_studio',
    category: 'finance',
    title: 'Excel Sheet Merger',
    description: 'Combine multiple Excel sheets into a single document with file origin tracking and custom headers.',
    icon: FileStack,
    guideKey: 'merger',
    keywords: 'merge combine append excel csv'
  },
  {
    key: 'sll-nominal',
    route: '/sll-nominal',
    requiredPermission: 'can_access_studio',
    category: 'exams',
    title: 'Venue-Wise Nominal Roll',
    description: 'Generate venue-wise nominal roll sheets and PDFs with merged student registration cells.',
    icon: FileText,
    guideKey: 'sll-nominal',
    keywords: 'nominal roll attendance hall ticket venue'
  },
  {
    key: 'qp-statement',
    route: '/qp-statement',
    requiredPermission: 'can_access_studio',
    category: 'exams',
    title: 'QP Statement Report',
    description: 'Compile daily printing lists and venue packing slips for examination question papers.',
    icon: CalendarRange,
    guideKey: 'qp-statement',
    keywords: 'question paper packet buffer print slip'
  },
  {
    key: 'qp-label',
    route: '/qp-label',
    requiredPermission: 'can_access_studio',
    category: 'exams',
    title: 'QP Label Generator',
    description: 'Generate packet covers and Question Paper envelope labels sorted by center and subject.',
    icon: TableProperties,
    guideKey: 'qp-label',
    keywords: 'envelope sticker label center venue'
  },
  {
    key: 'course-wise-venue-date',
    route: '/course-wise-venue-date',
    requiredPermission: 'can_access_studio',
    category: 'exams',
    title: 'Course Wise Venue Wise Datewise Report',
    description: 'Merge student pre-exam registration rosters with timetables into structured course allocations with candidate counts and verification keys.',
    icon: CalendarDays,
    guideKey: 'course-wise-venue-date',
    keywords: 'timetable pre-exam allocation count date'
  },
  {
    key: 'dump-extractor',
    route: '/dump-extractor',
    requiredPermission: 'can_access_studio',
    category: 'finance',
    title: 'Database Dump & Backup Extractor',
    description: 'Convert PostgreSQL COPY dumps, MySQL INSERT INTO, and PostgreSQL backup files (.sql, .dump) into structured Excel (.xlsx) workbooks with formats intact.',
    icon: Database,
    guideKey: 'dump-extractor',
    keywords: 'postgres sql mysql dump backup xlsx'
  },
  {
    key: 'compare',
    route: '/compare',
    requiredPermission: 'can_access_studio',
    category: 'finance',
    title: 'Data Comparison & Reconciliation',
    description: 'Fuzzy match & compare Excel datasets, identify partial matches, detect discrepancies, and export audit reports.',
    icon: GitCompare,
    guideKey: 'compare',
    keywords: 'diff audit exact match partial compare'
  },
  {
    key: 'shortener',
    route: '/shortener',
    requiredPermission: 'can_access_studio',
    category: 'utilities',
    title: 'URL Shortener & QR Studio',
    description: 'Create short links, custom aliases, high-res QR codes, and batch-shorten entire Excel roster columns.',
    icon: LinkIcon,
    guideKey: 'shortener',
    keywords: 'qr code short link alias url'
  },
  {
    key: 'image-tools',
    route: '/image-tools',
    requiredPermission: 'can_access_studio',
    category: 'utilities',
    title: 'Image Tools & Signature Studio',
    description: 'Form-ready photos and signatures at the exact size and KB, background removal, print sheets, hiding details, and picture editing.',
    icon: Sparkles,
    guideKey: 'image-tools',
    keywords: 'signature photo passport resize compress crop background remove print sheet hide face watermark kb png jpg webp'
  },
  {
    key: 'pdf-tools',
    route: '/pdf-tools',
    requiredPermission: 'can_access_studio',
    category: 'utilities',
    title: 'PDF Tool Studio',
    description: 'Arrange, merge, split, sign, fill, number, black out, lock and shrink PDFs, clean and read scans, and convert to and from Word, Excel, PowerPoint and pictures.',
    icon: FileText,
    guideKey: 'pdf-tools',
    keywords: 'pdf merge split compress watermark stamp sign redact form crop rotate header footer page number booklet scan ocr searchable password unlock word excel powerpoint jpg compare'
  },
  {
    key: 'admission-import',
    route: '/admission-import',
    requiredPermission: 'can_access_studio',
    category: 'admissions',
    title: 'Admission Import',
    description: 'Automate ingestion, sequence-agnostic schema normalization, lookup enrichment, and export to 40-column master XLSX.',
    icon: Database,
    guideKey: 'admission-import',
    keywords: 'admission dob yy-mm-dd workflowid collegeid'
  },
  {
    key: 'admission-row-wise',
    route: '/admission-row-wise',
    requiredPermission: 'can_access_studio',
    category: 'admissions',
    title: 'Admission report maker - Row Wise',
    description: 'Reshape wide admission spreadsheets with repeated course columns (CourseCode1..N) into normalized row-by-row course allocations.',
    icon: Database,
    guideKey: 'admission-row-wise',
    keywords: 'row wise pivot parentgroup coursecode'
  },
  {
    key: 'course-master-import',
    route: '/course-master-import',
    requiredPermission: 'can_access_studio',
    category: 'admissions',
    title: 'Course Master Import',
    description: 'Process course syllabus matrices into 37 standardized master columns with optional DSC 1 / 2 duplication and multi-subject exports.',
    icon: BookOpen,
    guideKey: 'course-master-import',
    keywords: 'course master syllabus groupmax dsc fyugp'
  },
  {
    key: 'affiliated-programs',
    route: '/affiliated-programs',
    requiredPermission: 'can_access_studio',
    category: 'admissions',
    title: 'Affiliated programme details',
    description: 'Split and explode comma-separated course details, extract course codes, names, programme year, and semester term.',
    icon: Building2,
    guideKey: 'affiliated-programs',
    keywords: 'affiliated programme course term semester'
  },
  {
    key: 'ades-result-calculator',
    route: '/ades-result-calculator',
    requiredPermission: 'can_access_studio',
    category: 'exams',
    title: 'ADES Result Calculator (Regular)',
    description: 'Aggregate regular student-course assessments with ESE (30% rule), CE, and 35% aggregate pass logic across 30 master columns.',
    icon: Calculator,
    guideKey: 'ades-result-calculator',
    keywords: 'ades regular result ese ce moderation'
  },
  {
    key: 'ades-supplementary-calculator',
    route: '/ades-supplementary-calculator',
    requiredPermission: 'can_access_studio',
    category: 'exams',
    title: 'ADES Supplementary / Improvement',
    description: 'Aggregate supplementary and improvement exams with multi-event historical carry-forward for CE and ESE components.',
    icon: Calculator,
    guideKey: 'ades-supplementary-calculator',
    accentOverride: '#6366f1',
    keywords: 'ades supplementary improvement historical'
  },
  {
    key: 'ades-pass-simulation',
    route: '/ades-pass-simulation',
    requiredPermission: 'can_access_studio',
    category: 'exams',
    title: 'ADES Pass Simulation (+0 to +10)',
    description: 'Course-wise & student-wise pass simulation across +0 to +10 moderation marks with exception sheets, comparison views, and official PDF statistics.',
    icon: TrendingUp,
    guideKey: 'ades-pass-simulation',
    accentOverride: '#10b981',
    keywords: 'simulation +0 +10 grace pdf statistics rescued'
  },
  {
    key: 'scheduler',
    route: '/scheduler',
    requiredPermission: 'can_access_scheduler',
    category: 'exams',
    title: 'Timetable Scheduler',
    description: 'A dedicated tool to isolate structural blocks, map execution dates, and generate sorted venue logs from multi-ZIP rosters.',
    icon: CalendarDays,
    guideKey: 'scheduler',
    keywords: 'timetable schedule zip mdc aec pool clash'
  },
  {
    key: 'payment-reconciler',
    route: '/payment-reconciler',
    requiredPermission: 'can_access_studio',
    category: 'finance',
    title: 'Payment Reconciliation Engine',
    description: 'Cross-reference Payment System (UPS) records against ATOM & SBI ePay gateways to audit fee debits and generate ACTION NEEDED ticket formats.',
    icon: CreditCard,
    guideKey: 'payment-reconciler',
    accentOverride: '#059669',
    keywords: 'ups atom sbi epay payment ticket rs rns'
  },
  {
    key: 'master-definitions',
    route: '/programme-college-definition',
    requiredPermission: 'can_access_studio',
    category: 'admissions',
    title: 'Programme & College Master Definitions',
    description: 'Define, map, import & manage reference codes for Programmes, Colleges, Castes, Categories, and encrypted User Details directories.',
    icon: SlidersHorizontal,
    guideKey: 'master-definitions',
    accentOverride: '#0284c7',
    keywords: 'lookup master programme college user details faculty'
  },
  {
    key: 'confisection-exam-report',
    route: '/confisection-exam-report',
    requiredPermission: 'can_access_studio',
    category: 'exams',
    title: 'Confisection Exam & Venue College Dispatch Report',
    description: 'Unified confidential examination suite: cross-programme student aggregates, QP packet calculations (20s/10s/5s), daily press print orders, venue packing slips, and college dispatch circulars.',
    icon: ShieldCheck,
    secondIcon: Mail,
    guideKey: 'confisection-exam-report',
    accentOverride: '#e11d48',
    keywords: 'confisection qp email college dispatch circular'
  },
  {
    key: 'student-course-aggregator',
    route: '/student-course-aggregator',
    requiredPermission: 'can_access_studio',
    category: 'exams',
    title: 'Student Course Selection & Mark Aggregator',
    description: 'Save & aggregate student course selections and marks across multiple Programme Terms against PRN and Seat Number in a unified view.',
    icon: GraduationCap,
    guideKey: 'student-course-aggregator',
    accentOverride: '#0d9488',
    keywords: 'student course selection prn seat number programme term adec bundle marks aggregator'
  },
  {
    key: 'seat-number-generator',
    route: '/seat-number-generator',
    requiredPermission: 'can_access_studio',
    category: 'exams',
    title: 'Seat Number Generator',
    description: 'Create new seat numbers from the merged student course workbook, in order of college, programme, AEC-2 paper, gender and name.',
    icon: Ticket,
    guideKey: 'seat-number-generator',
    accentOverride: '#7c3aed',
    keywords: 'seat number register hall ticket generate prn aec college programme code'
  }
];

export const ALL_TOOL_KEYS = TOOL_CATALOG.map((t) => t.key);

/**
 * Evaluates whether a given toolKey is visible & accessible for the current user.
 * - Admins with active status have access to all tools.
 * - Disabled users (`is_active === false`) are blocked from all tools.
 * - Explicit `permissions.allowed_tools` arrays strictly enforce per-tool allowlisting.
 * - Legacy accounts with `allowed_tools === null` fall back to `can_access_studio` / `can_access_scheduler`.
 */
export const isToolAllowedForUser = (toolKey, profile, permissions) => {
  if (!toolKey) return true;
  if (profile && profile.is_active === false) return false;
  if (profile?.is_admin) return true;
  if (!permissions) return false;

  if (Array.isArray(permissions.allowed_tools)) {
    return permissions.allowed_tools.includes(toolKey);
  }

  const toolDef = TOOL_CATALOG.find((t) => t.key === toolKey);
  if (!toolDef) return false;
  const reqPerm = toolDef.requiredPermission || 'can_access_studio';
  return permissions[reqPerm] === true;
};

/**
 * Computes normalized legacy studio/scheduler flags from an explicit `allowed_tools` list.
 */
export const deriveModuleFlagsFromTools = (allowedTools = []) => {
  const list = Array.isArray(allowedTools) ? allowedTools : [];
  return {
    can_access_scheduler: list.includes('scheduler'),
    can_access_studio: list.some((k) => k !== 'scheduler')
  };
};
