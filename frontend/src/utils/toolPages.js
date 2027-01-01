/**
 * One loader per tool page. Each page is its own download, fetched when the
 * tool is opened, or a moment earlier when the pointer rests on its card.
 */
export const TOOL_PAGE_LOADERS = {
  studio: () => import('../pages/StudioLayout'),
  scheduler: () => import('../pages/SchedulerPage'),
  revaluation: () => import('../pages/RevaluationPage'),
  splitter: () => import('../pages/SplitterPage'),
  merger: () => import('../pages/MergerPage'),
  'sll-nominal': () => import('../pages/SllNominalPage'),
  'qp-statement': () => import('../pages/QpStatementPage'),
  'qp-label': () => import('../pages/QpLabelPage'),
  compare: () => import('../pages/DataComparisonPage'),
  shortener: () => import('../pages/UrlShortenerPage'),
  'image-tools': () => import('../pages/ImageToolsPage'),
  'pdf-tools': () => import('../pages/PdfToolsPage'),
  'admission-import': () => import('../pages/AdmissionImportPage'),
  'admission-row-wise': () => import('../pages/AdmissionRowWisePage'),
  'course-master-import': () => import('../pages/CourseMasterImportPage'),
  'affiliated-programs': () => import('../pages/AffiliatedProgrammePage'),
  'ades-result-calculator': () => import('../pages/AdesResultCalculatorPage'),
  'ades-supplementary-calculator': () => import('../pages/AdesSupplementaryCalculatorPage'),
  'ades-pass-simulation': () => import('../pages/AdesPassSimulationPage'),
  'payment-reconciler': () => import('../pages/PaymentReconciliationPage'),
  'course-wise-venue-date': () => import('../pages/CourseWiseVenueDatePage'),
  'master-definitions': () => import('../pages/MasterLookupDefinitionPage'),
  'confisection-exam-report': () => import('../pages/ConfisectionExamReportPage'),
  'student-course-aggregator': () => import('../pages/StudentCourseAggregatorPage'),
  'seat-number-generator': () => import('../pages/SeatNumberGeneratorPage'),
  'dump-extractor': () => import('../pages/DatabaseDumpExtractorPage')
};

const started = new Set();

export const prefetchTool = (toolKey) => {
  const load = TOOL_PAGE_LOADERS[toolKey];
  if (!load || started.has(toolKey)) return;
  started.add(toolKey);
  // A failed early fetch is not an error: opening the tool tries again
  load().catch(() => started.delete(toolKey));
};
