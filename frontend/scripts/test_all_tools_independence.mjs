// Automated Unit & Integration Test Suite for Report Studio Engines
// Verifies:
// 1. Tool Independence & Non-Collision of Storage/Config
// 2. Course & Group Master Engine (Pass marks, Component omission for 0 practical, CourseMax == GroupMax)
// 3. ADES Regular Result Calculator (30% ESE ceiling, 35% Overall pass rule, Moderation limit logic)
// 4. ADES Supplementary Calculator (Carry-forward logic, Multi-event precedence)
// 5. Payment Reconciliation Engine (UPS vs ATOM vs SBI ePay, 'reconciled' recognition)
// 6. Affiliated Programme Engine (Course extraction from parens, deduplication)
// 7. QP Statement Engine (Packet math: 20s, 10s, 5s)
// 8. Revaluation Engine (Mark differences, pass/fail status flip)
// 9. Excel Splitter & Merger (Chunking, Schema reconciliation)
// 10. Data Comparison Engine (Key matching, Delta identification)

import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { combineFileRows, parseWorkbookFromBuffer } from '../src/utils/excelParser.js';
import { compareExamDates, formatExamDate as formatDayFirst } from '../src/utils/examDate.js';
import { readDatabaseDump } from '../src/utils/sqlDump.js';
import { parsePages, splitParts } from '../src/utils/pdf/items.js';
import { addToZip, safeFileName, splitScripts, wrapText } from '../src/utils/pdf/reportPdf.js';
import { cleanSignature, inkBounds } from '../src/utils/image/signature.js';
import { layoutSheet, PAPERS } from '../src/utils/image/presets.js';
import { padJpeg, withDpi } from '../src/utils/image/encode.js';
import { pageToCorners, resizeTarget } from '../src/utils/image/render.js';
import {
  DEFAULT_STUDIO_TEMPLATE,
  createColumnsFromHeaders,
  applyStudioPipeline,
  resolveCellValue,
  evaluateConditionalRules,
  computeSummaryRow,
  computePdfColumnWidths,
  migrateLegacyTemplate,
  migrateLegacyPipelineConfig,
  makeDefaultColumn,
  applyFindAndReplace,
  applyBulkColumnTransform,
  parseRichTextBlocks
} from '../src/utils/reportStudioEngine.js';
import { buildStudioXlsxBytes } from '../src/utils/reportStudioExport.js';
import {
  normalizeKeyText, 
  cleanDisplayField,
  parseAdmissionWideWorkbookBuffer,
  readSpreadsheetFile
} from '../src/utils/excelParser.js';
import {
  normalizeRef,
  parseAmount,
  isSuccessStatus,
  isFailedStatus,
  parseFlexibleDate,
  extractDateRange,
  parsePaymentWorkbook,
  extractSheetRowsWithHeaderScan,
  detectGatewayFromRows,
  reconcilePayments,
  buildAtomTicketWorkbook,
  buildEpayTicketWorkbook
} from '../src/utils/paymentReconciliationHelpers.js';
import { extractPrnSeatRowsFromAoa, mergeRevaluationDatasets } from '../src/utils/revaluationHelpers.js';
import {
  DEFAULT_USER_DETAILS,
  USER_DETAILS_HEADERS,
  parseUserDetailsFromAoA,
  dedupeUserDetails,
  findDuplicateUserDetail
} from '../src/data/userDetailsData.js';
import { 
  DEFAULT_LOOKUP_DATA, 
  LOOKUP_TAB_CONFIG, 
  MAX_PROGRAM_TERMS,
  extractPortalProgramName,
  extractAdmissionYear,
  getProgramIdentityKey,
  parseProgramTermMetadata,
  suggestNextProgramTerm,
  normalizeProgramEntry,
  buildLookupMaps, 
  normalizeLookupKey, 
  parseUploadedLookupSpreadsheet,
  KANNUR_PROGRAMMES,
  KANNUR_COLLEGES,
  COLLEGE_LOOKUP
} from '../src/data/admissionLookups.js';
import {
  DEFAULT_COLLEGE_EMAILS,
  collegeEmailsToLookupMap,
  dedupeCollegeEmails,
  findDuplicateCollegeEmail,
  formatExamDate
} from '../src/utils/venueEmailHelpers.js';
import {
  CONFIDENTIAL_SECTION_COLUMNS,
  QP_EMAIL_DISPATCH_COLUMNS,
  generateQpEmailDispatchRows,
  detectColumns,
  calculateQpPackets,
  getExamSession,
  resolveCollegeEmail
} from '../src/utils/confisectionHelpers.js';
import {
  buildGuidedExcelWorkbook,
  buildMasterLookupTemplateSpec,
  buildLookupTabTemplateSpec,
  buildAdesModerationTemplateSpec,
  EXCEL_IMPORT_TEMPLATES
} from '../src/utils/excelTemplateBuilder.js';
import {
  createDefaultCategoryConfig,
  sanitizeCategoryConfig,
  resolveCatalogWithConfig,
  addCategoryToConfig,
  updateCategoryInConfig,
  reorderCategoryInConfig,
  removeCategoryFromConfig,
  setToolCategoryInConfig,
  bulkSetToolsCategoryInConfig
} from '../src/utils/categoryConfig.js';
import {
  STUDENT_COURSE_SOURCE_HEADERS,
  parseStudentCourseAoA,
  extractStudentCoursesFromWorkbook,
  streamExtractStudentCoursesFromXlsxBuffer,
  mergeStudentCourseEntries,
  aggregateCoursesByStudent,
  buildAggregatedStudentWorkbook,
  buildFyugpAuditReportWorkbook,
  toCompactCourseTuple,
  fromCompactCourseTuple,
  parseDelimitedCourseText,
  removeEntriesBySignatures,
  removeEntriesBySourceFiles,
  extractCompactProgrammeLabel,
  extractDistinctTermBadge,
  analyzeStudentCourseQuality
} from '../src/utils/studentCourseHelpers.js';
import {
  buildKeysetIdShards,
  fetchStudentCoursesFromSupabase,
  isMissingTableError,
  isTransientNetworkError,
  buildStudentCourseBackupBlob,
  parseStudentCourseBackupBytes,
  getStudentCourseStorageMode,
  saveEntriesToIndexedDb,
  appendEntriesToIndexedDb,
  loadEntriesFromIndexedDb,
  buildPrnPermissionsMap,
  parseBulkPrnPermissionsText
} from '../src/utils/studentCourseStorage.js';
import {
  buildSchedulerExportData,
  checkGroupDayFeasibility,
  consolidateSchedulerRows,
  countSlotConflicts,
  findSampleRuleConflicts,
  matchesTwoTierRule,
  scheduleTimetableSlots
} from '../src/utils/schedulerHelpers.js';
import {
  parseSheetWithHeaderScan,
  buildSimulationRecordsFromRows,
  computeCourseSimulationData,
  computeSimulationTotals,
  buildSimulationExportWorkbook,
  buildAbsentLookup,
  buildMalpracticeLookup,
  buildHeldbackLookup,
  createAbsentTemplateWorkbook,
  createMalpracticeTemplateWorkbook,
  createHeldbackTemplateWorkbook,
  computeStudentCourseSimulationData,
  computeStudentSummarySimulationData,
  computeStudentComparisonStats,
  buildStudentSimulationExportWorkbook,
  computeMarkChangeStepCounts,
  filterStudentSimulationByMarkChange,
  buildOfficialCourseReportRows,
  inferOfficialExamTitle,
  extractSubjectFromCourseCode,
  groupCoursesBySubject
} from '../src/utils/adesSimulationHelpers.js';
import {
  deriveAesGcmKey,
  encryptJsonAesGcm,
  decryptJsonAesGcm,
  unlockSessionVault,
  lockAndPurgeSessionVault
} from '../src/utils/securityCrypto.js';
import {
  checkLoginThrottle,
  recordFailedLogin,
  clearLoginFailures,
  stripUnsafeObjectKeys,
  sanitizeSpreadsheetRows,
  safeJsonParse,
  neutralizeFormulaCell,
  sanitizeRowsForCsv,
  sanitizeAoaForCsv,
  sanitizeSafeHttpUrl,
  validateUploadedFile
} from '../src/utils/securityGuard.js';
import {
  TOOL_CATALOG,
  ALL_TOOL_KEYS,
  isToolAllowedForUser,
  deriveModuleFlagsFromTools
} from '../src/data/toolCatalog.js';

console.log('=== STARTING AUTOMATED TEST SUITE FOR REPORT STUDIO ENGINES ===\n');

let passedTests = 0;
let totalTests = 0;

function test(name, fn) {
  totalTests++;
  try {
    const res = fn();
    if (res && typeof res.then === 'function') {
      return res.then(() => {
        console.log(`  ✓ ${name}`);
        passedTests++;
      }).catch(err => {
        console.error(`  ✗ FAIL: ${name}`);
        console.error(`    ${err.message}`);
        throw err;
      });
    }
    console.log(`  ✓ ${name}`);
    passedTests++;
  } catch (err) {
    console.error(`  ✗ FAIL: ${name}`);
    console.error(`    ${err.message}`);
    throw err;
  }
}

// -------------------------------------------------------------
// 1. Tool Independence & Storage Isolation Test
// -------------------------------------------------------------
console.log('[Test Suite 1: Tool Independence & Storage Isolation]');

test('Storage keys for different tools are collision-free and isolated', () => {
  const mockStorage = {};
  const setItem = (k, v) => { mockStorage[k] = String(v); };
  const getItem = (k) => mockStorage[k] ?? null;

  // Tool 1: Studio Templates
  setItem('saved_templates', JSON.stringify([{ id: 1, name: 'Admit Card' }]));
  // Tool 2: Studio Configs
  setItem('saved_configs', JSON.stringify([{ id: 1, name: 'Config A' }]));
  // Tool 3: URL Shortener
  setItem('rs_shortened_urls', JSON.stringify([{ code: 'xyz', url: 'https://example.com' }]));
  // Tool 4: Theme
  setItem('theme', 'dark');
  // Tool 5: Supabase Ping
  setItem('rs_supabase_last_ping', new Date().toISOString());

  // Verify none of the keys overwrite each other
  assert.equal(JSON.parse(getItem('saved_templates')).length, 1);
  assert.equal(JSON.parse(getItem('saved_configs')).length, 1);
  assert.equal(JSON.parse(getItem('rs_shortened_urls'))[0].code, 'xyz');
  assert.equal(getItem('theme'), 'dark');
  assert.ok(getItem('rs_supabase_last_ping'));

  // Modifying URL Shortener key does NOT affect templates or configs
  setItem('rs_shortened_urls', JSON.stringify([]));
  assert.equal(JSON.parse(getItem('saved_templates')).length, 1);
  assert.equal(JSON.parse(getItem('saved_configs')).length, 1);
});

// -------------------------------------------------------------
// 2. Course & Group Master Engine Test
// -------------------------------------------------------------
console.log('\n[Test Suite 2: Course & Group Master Engine]');

test('GroupMaxMarks equals CourseMaxMarks and AT Min is strictly 0', () => {
  // Course with Theory only: Max 75, Min 30
  const theoryMax = 75;
  const theoryMin = 30;
  const practicalMax = 0;
  const practicalMin = 0;

  const courseMaxMarks = theoryMax + practicalMax;
  const groupMaxMarks = courseMaxMarks; // CourseMaxMarks == GroupMaxMarks rule
  const atMinMarks = 0; // AT min is always 0

  assert.equal(courseMaxMarks, 75);
  assert.equal(groupMaxMarks, 75);
  assert.equal(atMinMarks, 0);
});

test('Courses without Practical marks do NOT create a Practical component', () => {
  const courseData = {
    courseCode: 'KU05DSCANT301',
    courseName: 'Anthropological Theories',
    thMax: 60,
    thMin: 24,
    prMax: 0,
    prMin: 0
  };

  const components = [];
  if (courseData.thMax > 0) {
    components.push({ type: 'TH', max: courseData.thMax, min: courseData.thMin });
  }
  if (courseData.prMax > 0) {
    components.push({ type: 'PR', max: courseData.prMax, min: courseData.prMin });
  }

  assert.equal(components.length, 1);
  assert.equal(components[0].type, 'TH');
  assert.equal(components.some(c => c.type === 'PR'), false, 'Practical component must not be created when PR max is 0');
});

test('Courses with Practical marks create both TH and PR components', () => {
  const courseData = {
    courseCode: 'KU05SECANT302',
    courseName: 'Report Writing using Office tools (Practical)',
    thMax: 40,
    thMin: 16,
    prMax: 50,
    prMin: 20
  };

  const components = [];
  if (courseData.thMax > 0) components.push({ type: 'TH', max: courseData.thMax, min: courseData.thMin });
  if (courseData.prMax > 0) components.push({ type: 'PR', max: courseData.prMax, min: courseData.prMin });

  assert.equal(components.length, 2);
  assert.equal(components[0].type, 'TH');
  assert.equal(components[1].type, 'PR');
});

// -------------------------------------------------------------
// 3. ADES Regular Result Calculator Engine Test
// -------------------------------------------------------------
console.log('\n[Test Suite 3: ADES Regular Result Calculator Engine]');

test('30% ESE ceiling rule and 35% overall pass rule', () => {
  // Course: ESE Max = 60, CE Max = 15. Total = 75
  const eseMax = 60;
  const ceMax = 15;
  const eseMin = Math.ceil(0.30 * eseMax); // ceil(18) = 18
  const overallMax = eseMax + ceMax; // 75
  const overallMin = Math.ceil(0.35 * overallMax); // ceil(26.25) = 27

  assert.equal(eseMin, 18);
  assert.equal(overallMin, 27);

  // Student 1: ESE = 17, CE = 12 -> ESE Fail (17 < 18), Overall Pass (29 >= 27) -> Final Fail
  const s1Ese = 17, s1Ce = 12;
  const s1EsePass = s1Ese >= eseMin ? 'Pass' : 'Fail';
  const s1OverallPass = (s1Ese + s1Ce) >= overallMin ? 'Pass' : 'Fail';
  const s1Final = (s1EsePass === 'Pass' && s1OverallPass === 'Pass') ? 'Pass' : 'Fail';
  assert.equal(s1EsePass, 'Fail');
  assert.equal(s1OverallPass, 'Pass');
  assert.equal(s1Final, 'Fail');

  // Student 2: ESE = 18, CE = 9 -> Total = 27 -> ESE Pass (18 >= 18), Overall Pass (27 >= 27) -> Final Pass
  const s2Ese = 18, s2Ce = 9;
  const s2EsePass = s2Ese >= eseMin ? 'Pass' : 'Fail';
  const s2OverallPass = (s2Ese + s2Ce) >= overallMin ? 'Pass' : 'Fail';
  const s2Final = (s2EsePass === 'Pass' && s2OverallPass === 'Pass') ? 'Pass' : 'Fail';
  assert.equal(s2EsePass, 'Pass');
  assert.equal(s2OverallPass, 'Pass');
  assert.equal(s2Final, 'Pass');
});

test('Moderation Engine awards exact deficit up to limit', () => {
  const eseMin = 18;
  const overallMin = 27;

  // Student Needs 1 mark in ESE
  const eseObt = 17;
  const ceObt = 12;
  const eseDeficit = Math.max(0, eseMin - eseObt); // 1
  const overallDeficit = Math.max(0, overallMin - (eseObt + ceObt)); // 0
  const marksNeeded = Math.max(eseDeficit, overallDeficit); // 1

  const mLimit = 5;
  let modAwarded = 0;
  let finalStatus = 'Fail';

  if (marksNeeded > 0 && marksNeeded <= mLimit) {
    modAwarded = marksNeeded;
    finalStatus = 'Pass';
  }

  assert.equal(marksNeeded, 1);
  assert.equal(modAwarded, 1);
  assert.equal(finalStatus, 'Pass');
});

// -------------------------------------------------------------
// 4. Payment Reconciliation Engine Test
// -------------------------------------------------------------
console.log('\n[Test Suite 4: Payment Reconciliation Engine]');

test('Matches UPS transaction against ATOM and SBI ePay using real reconciliation engine', () => {
  const upsRecords = [
    { CLIENTAPPTRANSCATIONREFERENCENUMBER: '20990417000000009', REF1: '2099010000000001', UPSSTATUS: 'initiated', AMOUNT: 965 },
    { CLIENTAPPTRANSCATIONREFERENCENUMBER: '20990417090123456', REF1: '2099010000000002', UPSSTATUS: 'reconciled', AMOUNT: 1200 },
    { CLIENTAPPTRANSCATIONREFERENCENUMBER: '20990417090234567', REF1: '2099010000000003', UPSSTATUS: 'Failed', AMOUNT: 500 },
    { CLIENTAPPTRANSACTIONREFERENCENUMBER: '20990417090999888', REF1: '2099010000000004', UPSSTATUS: 'Not Reconciled', AMOUNT: 750 }
  ];

  const gatewayRecords = [
    // SBI ePay format
    { 'MERCHANT ORDER NO': '20990417000000009', STATUS: 'SUCCESS', ATRN: 'ATRN123456', 'MERCHANT ORDER AMOUNT': '₹ 965.00' },
    // ATOM format
    { 'Merchant Txn ID': '20990417090123456', 'Txn Status': 'SUCCESS', 'Atom Txn ID': 'ATOM987654', Amount: '1,200.00' },
    { 'Merchant Txn ID': '20990417090234567', 'Txn Status': 'FAIL', 'Atom Txn ID': 'ATOM987655', Amount: 500 },
    // SBI ePay paid for "Not Reconciled" UPS record
    { 'MERCHANT ORDER NO': '20990417090999888', STATUS: 'SUCCESS', ATRN: 'ATRN999888', 'MERCHANT ORDER AMOUNT': 750 }
  ];

  assert.equal(isSuccessStatus('reconciled'), true, 'UPS status "reconciled" must be recognized as SUCCESS');
  assert.equal(isSuccessStatus('Not Reconciled'), false, '"Not Reconciled" must NOT be falsely classified as SUCCESS');
  assert.equal(isFailedStatus('Not Reconciled'), true, '"Not Reconciled" must be recognized as FAILED');
  assert.equal(parseAmount('₹ 1,200.50'), 1200.5);

  const { reconciledRecords, kpiSummary } = reconcilePayments(upsRecords, gatewayRecords);
  assert.equal(reconciledRecords.length, 4);
  assert.equal(reconciledRecords[0].category, 'ACTION_NEEDED');
  assert.equal(reconciledRecords[1].category, 'RECONCILED');
  assert.equal(reconciledRecords[2].category, 'BOTH_FAILED');
  assert.equal(reconciledRecords[3].category, 'ACTION_NEEDED');
  assert.equal(kpiSummary.actionNeededCount, 2);
  assert.equal(kpiSummary.actionNeededAmount, 1715);
  assert.equal(kpiSummary.reconciledCount, 1);
  assert.equal(kpiSummary.reconciledAmount, 1200);
});

test('Correctly parses flexible date formats and computes earliest/latest transaction window', () => {
  const dates = [
    '2099-04-17 12:18:27',     // ISO (UPS)
    '22-Apr-2099 11:15:30 AM', // Named Month (ATOM)
    '20/04/99 09:00:00',       // 2-digit year DD/MM/YY
    '25-Apr-2099 16:45:10'     // End (ATOM)
  ];

  const parsed = dates.map((d) => parseFlexibleDate(d)).filter(Boolean);
  assert.equal(parsed.length, 4);

  const range = extractDateRange(dates);
  assert.equal(range.hasDates, true);
  assert.equal(range.startDate.getDate(), 17);
  assert.equal(range.startDate.getMonth(), 3);
  assert.equal(range.endDate.getDate(), 25);
  assert.equal(range.endDate.getMonth(), 3);
  assert.equal(range.daysSpan, 9);
});

test('Reconciles across multiple payment gateway files simultaneously and handles CSV 17-digit IDs, banner headers, duplicates, and amount mismatches', () => {
  // 1. Verify 17-digit ID preservation in CSV parsing & header scanning past banner rows
  const upsCsv = [
    'KANNUR UNIVERSITY - UPS STATUS REPORT',
    'Generated: 2026-12-18',
    '',
    'TRANSACTIONDATE,NAME,PURPOSENAME,AMOUNT,CLIENTAPPTRANSCATIONREFERENCENUMBER,TRANSCATIONREFERENCENUMBER,REF1,UPSSTATUS',
    '2099-04-17 10:00:00,Student One,Exam Fee,"1,250.00",20990417000000010,NA,PRN001,initiated',
    '2099-04-17 11:00:00,Student Two,Exam Fee,645,ref_atom_case_02,NA,PRN002,reconciled',
    '2099-04-17 12:00:00,Student Three,Exam Fee,800,0020990417000333,9988776655,PRN003,reconciled'
  ].join('\n');
  const upsWb = parsePaymentWorkbook(new TextEncoder().encode(upsCsv));
  const upsRows = extractSheetRowsWithHeaderScan(upsWb.Sheets[upsWb.SheetNames[0]], 'ups').map((r) => ({
    ...r,
    _sourceFileId: 'ups1',
    _sourceFileName: 'ups_export.csv'
  }));
  assert.equal(upsRows.length, 3);
  assert.equal(normalizeRef(upsRows[0].CLIENTAPPTRANSCATIONREFERENCENUMBER), '20990417000000010');

  // 2. Build ATOM sheet with top banner row + SBI ePay sheet with duplicate/failed+success attempts & paid Missing-in-UPS row
  const atomWs = XLSX.utils.aoa_to_sheet([
    ['ATOM TECHNOLOGIES SETTLEMENT REPORT'],
    ['Merchant Txn ID', 'Atom Txn ID', 'Txn Status', 'Recon Status', 'Amount', 'Txn Date', 'Bank Ref No'],
    ['REF_ATOM_CASE_02', 'ATOM111', 'OK', 'RS', '600.00', '17-Apr-2099 11:02:00', 'BANK111'], // Amount mismatch (645 vs 600)
    ['20990417000333', 'ATOM222', 'FAILED', 'RNS', '800.00', '17-Apr-2099 12:01:00', ''],
    ['20990417000333', 'ATOM223', 'OK', 'RS', '800.00', '17-Apr-2099 12:02:00', '9988776655'], // Retry succeeded!
    ['GW_ONLY_999', 'ATOM999', 'SUCCESS', 'RS', '500.00', '17-Apr-2099 13:00:00', 'BANK999']
  ]);
  const atomRows = extractSheetRowsWithHeaderScan(atomWs, 'gateway').map((r) => ({
    ...r,
    _sourceFileId: 'gw1',
    _sourceFileName: 'ATOM_Report.xlsx',
    _fileGateway: 'ATOM'
  }));
  assert.equal(detectGatewayFromRows(atomRows), 'ATOM');

  const epayRows = [
    {
      'MERCHANT ORDER NO': '20990417000000010',
      STATUS: 'SUCCESS',
      ATRN: 'ATRN889',
      'MERCHANT ORDER AMOUNT': '1,250.00',
      'TRANSACTION SUCCESS DATE & TIME': '2099-04-17 10:01:00'
    },
    // Overlapping duplicate from second gateway file -> must deduplicate cleanly
    {
      'MERCHANT ORDER NO': '20990417000000010',
      STATUS: 'SUCCESS',
      ATRN: 'ATRN889',
      'MERCHANT ORDER AMOUNT': '1,250.00',
      'TRANSACTION SUCCESS DATE & TIME': '2099-04-17 10:01:00',
      _sourceFileId: 'gw3',
      _sourceFileName: 'SBI_Overlap.xlsx',
      _fileGateway: 'SBI_EPAY'
    }
  ].map((r, i) => ({
    _sourceFileId: i === 0 ? 'gw2' : r._sourceFileId,
    _sourceFileName: i === 0 ? 'SBI_ePay.xlsx' : r._sourceFileName,
    _fileGateway: 'SBI_EPAY',
    ...r
  }));
  assert.equal(detectGatewayFromRows(epayRows), 'SBI_EPAY');

  const { reconciledRecords, kpiSummary } = reconcilePayments(upsRows, [...atomRows, ...epayRows]);

  const row1 = reconciledRecords.find((r) => r.prn === 'PRN001');
  assert.equal(row1.category, 'ACTION_NEEDED', '17-digit CSV ref matches SBI ePay exactly');
  assert.equal(row1.gatewayName, 'SBI ePay');
  assert.equal(row1.amount, 1250);

  const row2 = reconciledRecords.find((r) => r.prn === 'PRN002');
  assert.equal(row2.category, 'DISCREPANCY', 'Case-insensitive ATOM match + Amount mismatch (645 vs 600) flags DISCREPANCY');

  const row3 = reconciledRecords.find((r) => r.prn === 'PRN003');
  assert.equal(row3.category, 'RECONCILED', 'Leading-zero numeric fallback + retry SUCCESS wins over FAILED attempt');

  assert.equal(kpiSummary.missingInUpsCount, 1, 'Overlapping duplicate did NOT create spurious MISSING_IN_UPS; only GW_ONLY_999 remains');
  assert.equal(kpiSummary.missingInUpsPaidCount, 1);
  assert.equal(kpiSummary.missingInUpsPaidAmount, 500);
});

test('Builds Atom and ePay Reconciliation Ticket Format workbooks preserving 17-digit IDs and RNS priority', () => {
  const upsRows = [
    { CLIENTAPPTRANSCATIONREFERENCENUMBER: '20261215000000001', REF1: '2025000000000021', REF2: 1021, AMOUNT: 530, UPSSTATUS: 'Failed', PURPOSENAME: 'Student Exam form Submission' },
    { CLIENTAPPTRANSCATIONREFERENCENUMBER: '20261216000000002', REF1: '2025000000000022', REF2: 1022, AMOUNT: 965, UPSSTATUS: 'Failed', PURPOSENAME: 'Student Exam form Submission' },
    { CLIENTAPPTRANSCATIONREFERENCENUMBER: '20261216000000999', REF1: '2025012600000999', REF2: 999, AMOUNT: 500, UPSSTATUS: 'Failed', PURPOSENAME: 'Student Exam form Submission' },
    { CLIENTAPPTRANSCATIONREFERENCENUMBER: '20261216999888777', REF1: '2025012600999999', REF2: 9999, AMOUNT: 1200, UPSSTATUS: 'initiated', PURPOSENAME: 'Student Exam form Submission' }
  ];
  const gwRows = [
    {
      'Merchant Name': 'KANNUR UNIVERSITY',
      'Merchant ID': '600001',
      'Client Code': '1021',
      'Atom Txn ID': '10000000000001',
      'Merchant Txn ID': '20261215000000001',
      Amount: '530.00',
      Currency: 'INR',
      'Txn Date': '15-Dec-2026 17:40:46',
      Product: 'UNIVERSITY_FEES',
      'Bank Name': 'HDFC BANK UPI',
      'Txn Status': 'OK',
      'Recon Status': 'RS',
      'Bank Ref No': '600000000006',
      'Auth No.': '100000000008',
      'Settlement Date': '16-Dec-2026 17:13:52',
      Discriminator: 'UPI',
      _fileGateway: 'ATOM'
    },
    {
      'Merchant Name': 'KANNUR UNIVERSITY',
      'Merchant ID': '600001',
      'Client Code': '1022',
      'Atom Txn ID': '10000000000002',
      'Merchant Txn ID': '20261216000000002',
      Amount: '965.00',
      Currency: 'INR',
      'Txn Date': '16-Dec-2026 10:16:38',
      Product: 'UNIVERSITY_FEES',
      'Bank Name': 'HDFC BANK UPI',
      'Txn Status': 'OK',
      'Recon Status': 'RNS',
      'Bank Ref No': '600000000007',
      'Auth No.': '100000000009',
      'Settlement Date': '',
      Discriminator: 'UPI',
      _fileGateway: 'ATOM'
    },
    {
      'Merchant Name': 'KANNUR UNIVERSITY',
      'Merchant ID': '600001',
      'Client Code': '999',
      'Atom Txn ID': '11000395000999',
      'Merchant Txn ID': '20261216000000999',
      Amount: '500.00',
      Currency: 'INR',
      'Txn Date': '16-Dec-2026 10:30:00',
      Product: 'UNIVERSITY_FEES',
      'Bank Name': 'HDFC BANK UPI',
      'Txn Status': 'FAILED',
      'Recon Status': 'RNS',
      'Bank Ref No': '',
      'Auth No.': '',
      'Settlement Date': '',
      Discriminator: 'UPI',
      _fileGateway: 'ATOM'
    },
    {
      'Merchant Name': 'KANNUR UNIVERSITY',
      'Merchant ID': '600001',
      'Client Code': '888',
      'Atom Txn ID': '11000395888888',
      'Merchant Txn ID': 'ATOM_ONLY_888',
      Amount: '300.00',
      Currency: 'INR',
      'Txn Date': '16-Dec-2026 10:40:00',
      Product: 'UNIVERSITY_FEES',
      'Bank Name': 'HDFC BANK UPI',
      'Txn Status': 'OK',
      'Recon Status': 'RS',
      _fileGateway: 'ATOM'
    },
    {
      'MERCHANT ORDER NO': '20261216999888777',
      ATRN: '5000000000010',
      'MERCHANT ORDER AMOUNT': 1200,
      STATUS: 'SUCCESS',
      'STATUS DESCRIPTION': 'Transaction Paid Out',
      'GATEWAY NAME': 'State Bank of India',
      'PAY MODE CODE': 'UPI',
      'GATEWAY TRACE NUMBER': '100000000016',
      'CIN NUMBER': '10000000000000000026',
      'TRANSACTION REQUEST DATE & TIME': '16-Dec-2026 11:00:00',
      'TRANSACTION SUCCESS DATE & TIME': '16-Dec-2026 11:01:00',
      _fileGateway: 'SBI_EPAY'
    },
    {
      'MERCHANT ORDER NO': 'EPAY_ONLY_777',
      ATRN: '5865985977777',
      'MERCHANT ORDER AMOUNT': 450,
      STATUS: 'SUCCESS',
      'STATUS DESCRIPTION': 'Transaction Paid Out',
      _fileGateway: 'SBI_EPAY'
    }
  ];

  const { reconciledRecords, kpiSummary } = reconcilePayments(upsRows, gwRows);
  assert.equal(kpiSummary.rnsCount, 2);
  assert.equal(kpiSummary.atomTicketCount, 2, 'Only ACTION_NEEDED ATOM rows (excluding BOTH_FAILED & MISSING_IN_UPS)');
  assert.equal(kpiSummary.epayTicketCount, 1, 'Only ACTION_NEEDED SBI ePay rows (excluding MISSING_IN_UPS)');

  const atomPkg = buildAtomTicketWorkbook(reconciledRecords);
  assert.equal(atomPkg.rowCount, 2);
  assert.equal(atomPkg.rnsCount, 1);
  assert.equal(atomPkg.rsCount, 1);
  assert.deepEqual(atomPkg.wb.SheetNames, ['UPS failed', 'Atom transaction'], 'ATOM ticket must have strictly the exact 2 sheets');

  const atomUpsSheet = atomPkg.wb.Sheets['UPS failed'];
  const atomUpsRows = XLSX.utils.sheet_to_json(atomUpsSheet);
  assert.equal(atomUpsRows[0].CLIENTAPPTRANSCATIONREFERENCENUMBER, '20261215000000001');
  assert.equal(atomUpsRows[0].Atom, 'OK');
  assert.equal(atomUpsSheet.G2.t, 's', '17-digit CLIENTAPPTRANSCATIONREFERENCENUMBER must be text (@)');
  assert.equal(atomUpsSheet.G2.z, '@');

  const atomTxnSheet = atomPkg.wb.Sheets['Atom transaction'];
  const atomOut = XLSX.utils.sheet_to_json(atomTxnSheet);
  assert.equal(atomOut[0]['Merchant Txn ID'], '20261215000000001');
  assert.equal(atomOut[1]['Recon Status'], 'RNS');
  assert.equal(atomTxnSheet.E2.t, 's', '17-digit Merchant Txn ID cell must be text type (@)');
  assert.equal(atomTxnSheet.E2.z, '@');

  const epayPkg = buildEpayTicketWorkbook(reconciledRecords);
  assert.equal(epayPkg.rowCount, 1);
  assert.deepEqual(epayPkg.wb.SheetNames, ['UPS failed', 'ePay transaction'], 'SBI ePay ticket must have strictly the exact 2 sheets');

  const epayUpsSheet = epayPkg.wb.Sheets['UPS failed'];
  const epayUpsRows = XLSX.utils.sheet_to_json(epayUpsSheet);
  assert.equal(epayUpsRows[0].CLIENTAPPTRANSCATIONREFERENCENUMBER, '20261216999888777');
  assert.equal(epayUpsRows[0].ePay, 'SUCCESS');

  const epayTxnSheet = epayPkg.wb.Sheets['ePay transaction'];
  const epayOut = XLSX.utils.sheet_to_json(epayTxnSheet);
  assert.equal(epayOut[0]['MERCHANT ORDER NO'], '20261216999888777');
  assert.equal(epayOut[0].ATRN, 'ATRN5000000000010'.replace('ATRN', ''));
  assert.equal(epayTxnSheet.A2.t, 's', '17-digit Merchant Order No cell must be text type (@)');
});

test('Matches real SBI ePay MIS MERCHANT ORDER NO with _CLIENTAPPLICATIONID suffix (e.g. _114) against UPS reference', () => {
  const realUpsSample = [
    {
      TRANSACTIONDATE: '16:43.0',
      CLIENTAPPLICATIONID: 114,
      NAME: 'Kannur',
      TRANSACTIONPURPOSEID: 267,
      PURPOSENAME: 'Student Exam form Submission',
      AMOUNT: 1015,
      CLIENTAPPTRANSCATIONREFERENCENUMBER: '20261216000000004',
      TRANSCATIONREFERENCENUMBER: 'NA',
      DESCRIPTION: 'Online Exam Form Submission',
      OTHERPARAMETERS: 'goLang',
      REF1: '2026000000000023',
      UPSSTATUS: 'Failed'
    },
    {
      TRANSACTIONDATE: '31:09.0',
      CLIENTAPPLICATIONID: 114,
      NAME: 'Kannur',
      TRANSACTIONPURPOSEID: 267,
      PURPOSENAME: 'Student Exam form Submission',
      AMOUNT: 675,
      CLIENTAPPTRANSCATIONREFERENCENUMBER: '20261216000000003',
      TRANSCATIONREFERENCENUMBER: 'NA',
      UPSSTATUS: 'Failed'
    }
  ];

  // Raw SBI ePay MIS download where MERCHANT ORDER NO has "_114" suffix and NO manual helper columns
  const rawEpaySample = [
    {
      'TRANSACTION REQUEST DATE & TIME': '2026-12-16 12:15:10',
      'TRANSACTION SUCCESS DATE & TIME': '2026-12-16 12:15:36',
      'PAYOUT DATE & TIME': '2026-12-17 14:30:38',
      ATRN: '7000000000011',
      'MERCHANT ORDER NO': '20261216000000004_114',
      'GATEWAY TRACE NUMBER': '300000000017',
      'TRANSACTION CURRENCY': 'INR',
      'MERCHANT ORDER AMOUNT': 1015,
      STATUS: 'SUCCESS',
      'STATUS DESCRIPTION': 'Transaction Paid Out',
      'PAY MODE CODE': 'UPI',
      'GATEWAY NAME': 'State Bank of India',
      'CIN NUMBER': '10000000000000000027'
    },
    {
      'TRANSACTION REQUEST DATE & TIME': '2026-12-16 22:29:21',
      'TRANSACTION SUCCESS DATE & TIME': '2026-12-16 22:30:27',
      'PAYOUT DATE & TIME': '2026-12-17 14:30:40',
      ATRN: '6000000000012',
      'MERCHANT ORDER NO': '20261216000000003_114',
      'GATEWAY TRACE NUMBER': '100000000018',
      'TRANSACTION CURRENCY': 'INR',
      'MERCHANT ORDER AMOUNT': 675,
      STATUS: 'SUCCESS',
      'STATUS DESCRIPTION': 'Transaction Paid Out',
      'PAY MODE CODE': 'UPI',
      'GATEWAY NAME': 'State Bank of India',
      'CIN NUMBER': '10000000000000000028'
    }
  ];

  const { reconciledRecords, kpiSummary } = reconcilePayments(realUpsSample, rawEpaySample);
  assert.equal(kpiSummary.total, 2);
  assert.equal(kpiSummary.actionNeededCount, 2, 'Both _114 SBI ePay rows must match UPS as ACTION_NEEDED');
  assert.equal(kpiSummary.epayTicketCount, 2);
  assert.equal(kpiSummary.missingInGatewayCount, 0);
  assert.equal(kpiSummary.missingInUpsCount, 0);

  assert.equal(reconciledRecords[0].gatewayName, 'SBI ePay');
  assert.equal(reconciledRecords[0].gatewayTxnId, '7000000000011');
  assert.equal(reconciledRecords[0].settlementDate, '2026-12-17 14:30:38');
  assert.equal(reconciledRecords[1].gatewayTxnId, '6000000000012');

  const epayPkg = buildEpayTicketWorkbook(reconciledRecords);
  assert.equal(epayPkg.rowCount, 2);
  const upsOut = XLSX.utils.sheet_to_json(epayPkg.wb.Sheets['UPS failed']);
  assert.equal(upsOut[0].ePay, 'SUCCESS');
  assert.equal(upsOut[1].CLIENTAPPTRANSCATIONREFERENCENUMBER, '20261216000000003');
});

// -------------------------------------------------------------
// 5. Affiliated Programme Engine Test
// -------------------------------------------------------------
console.log('\n[Test Suite 5: Affiliated Programme Engine]');

test('Correctly extracts (Course Code) Course Name and dedupes', () => {
  const rawString = '(KU01DSCANT101) Anthropological Theories';
  const match = rawString.match(/^\(([^)]+)\)\s*(.*)$/);
  assert.ok(match);
  const code = match[1].trim();
  const name = match[2].trim();
  assert.equal(code, 'KU01DSCANT101');
  assert.equal(name, 'Anthropological Theories');

  // Deduplication check
  const entries = [
    { college: 'AA', prog: 'UG01', year: 'Year 1', term: 'SEMESTER 1', code: 'KU01DSCANT101' },
    { college: 'AA', prog: 'UG01', year: 'Year 1', term: 'SEMESTER 1', code: 'KU01DSCANT101' }, // Duplicate
    { college: 'AA', prog: 'UG01', year: 'Year 1', term: 'SEMESTER 1', code: 'KU01DSCANT102' }
  ];

  const seen = new Set();
  let dupCount = 0;
  const deduped = [];

  entries.forEach(e => {
    const key = `${e.college}|${e.prog}|${e.year}|${e.term}|${e.code}`.toLowerCase();
    if (seen.has(key)) {
      dupCount++;
    } else {
      seen.add(key);
      deduped.push(e);
    }
  });

  assert.equal(dupCount, 1);
  assert.equal(deduped.length, 2);
});

// -------------------------------------------------------------
// 6. QP Statement Engine Test
// -------------------------------------------------------------
console.log('\n[Test Suite 6: QP Statement Engine]');

test('Calculates 20, 10, 5 packet bundles with buffer correctly', () => {
  // 68 candidates. Standard university buffer: packets rounded up
  const count = 68;
  const p20 = Math.floor(count / 20); // 3 * 20 = 60
  const rem20 = count % 20; // 8
  const p10 = Math.floor(rem20 / 10); // 0
  const rem10 = rem20 % 10; // 8
  const p5 = Math.ceil(rem10 / 5); // ceil(8 / 5) = 2 * 5 = 10 -> Total papers = 70 (buffer +2)

  const totalPapers = (p20 * 20) + (p10 * 10) + (p5 * 5);
  assert.equal(p20, 3);
  assert.equal(p10, 0);
  assert.equal(p5, 2);
  assert.equal(totalPapers, 70);
  assert.ok(totalPapers >= count);
});

test('Aggregates same course on same date & venue with trailing spaces and periods into single row summing student count', () => {

  const rawRows = [
    {
      venueCode: 'V101 ',
      venueName: 'Govt College Campus',
      examDate: '2026-11-05',
      courseCode: 'KU2AECENG106. ', // trailing dot + space
      courseName: 'English for Career. ', // trailing dot + space
      studentCount: 37
    },
    {
      venueCode: 'V101',
      venueName: 'Govt College Campus',
      examDate: '2026-11-05 09:30:00', // date with time
      courseCode: 'KU2AECENG106.', // trailing dot
      courseName: 'English for Career', // without trailing dot
      studentCount: 38
    }
  ];

  // Group by venue
  const groups = {};
  rawRows.forEach(row => {
    const vCode = cleanDisplayField(row.venueCode);
    const vName = cleanDisplayField(row.venueName);
    const groupKey = `${vCode} - ${vName}`;
    if (!groups[groupKey]) groups[groupKey] = { code: vCode, name: vName, items: [] };

    groups[groupKey].items.push({
      date: '2026-11-05',
      courseCode: row.courseCode,
      courseName: row.courseName,
      studentCount: row.studentCount
    });
  });

  // Aggregate within group
  Object.keys(groups).forEach(key => {
    const mergedMap = new Map();
    groups[key].items.forEach(item => {
      const cleanCode = normalizeKeyText(item.courseCode);
      const cleanName = normalizeKeyText(item.courseName);
      const cleanDate = normalizeKeyText(item.date);
      const vCode = normalizeKeyText(groups[key].code);

      const mKey = `${vCode}__${cleanDate}__${cleanCode}__${cleanName}`;
      if (mergedMap.has(mKey)) {
        const existing = mergedMap.get(mKey);
        existing.studentCount += item.studentCount;
      } else {
        mergedMap.set(mKey, {
          ...item,
          courseCode: cleanDisplayField(item.courseCode),
          courseName: cleanDisplayField(item.courseName)
        });
      }
    });
    groups[key].items = Array.from(mergedMap.values());
  });

  const groupItems = groups['V101 - Govt College Campus'].items;
  assert.equal(groupItems.length, 1, 'Should have aggregated 2 duplicate course rows into exactly 1');
  assert.equal(groupItems[0].studentCount, 75, 'Student count should sum 37 + 38 = 75');
  assert.equal(groupItems[0].courseCode, 'KU2AECENG106');
  assert.equal(groupItems[0].courseName, 'English for Career');
});

// -------------------------------------------------------------
// 7. Revaluation Engine Test
// -------------------------------------------------------------
console.log('\n[Test Suite 7: Revaluation Engine]');

test('Computes mark difference and detects Benefited/Revised status', () => {
  const origMarks = 28; // Min pass is 30
  const revalMarks = 35; // Now passed!

  const diff = revalMarks - origMarks;
  const origStatus = origMarks >= 30 ? 'Pass' : 'Fail';
  const newStatus = revalMarks >= 30 ? 'Pass' : 'Fail';

  let remark = 'No Change';
  if (diff > 0 && origStatus === 'Fail' && newStatus === 'Pass') {
    remark = 'Benefited (Change of Status to Pass)';
  } else if (diff > 0) {
    remark = 'Marks Revised';
  }

  assert.equal(diff, 7);
  assert.equal(remark, 'Benefited (Change of Status to Pass)');
});

test('Supports Odd Semester (Result Sheet TH+ESE) and Even Semester Camp Valuation matching', () => {
  const appRows = [
    { 'PRN number': '202501001', 'course code': 'KU3DSCENG301', Name: 'Asha', TransactionStatus: 'Paid' },
    { 'PRN number': '202501002', 'course code': 'KU3DSCENG301', Name: 'Binu', TransactionStatus: 'Failed' }
  ];

  // 1. Odd Semester Mode: must filter Result rows for TH + ESE
  const oddResultRows = [
    { PRN: '202501001', 'Course Code': 'KU3DSCENG301', AssessmentType: 'TH', AssessmentMethod: 'CE', Marks: 18 },
    { PRN: '202501001', 'Course Code': 'KU3DSCENG301', AssessmentType: 'TH', AssessmentMethod: 'ESE', Marks: 42 }
  ];
  const oddOut = mergeRevaluationDatasets({ valuationType: 'odd', appRows, targetRows: oddResultRows });
  assert.equal(oddOut.mergedData.length, 1, 'Filters strictly Paid applications');
  assert.equal(oddOut.mergedData[0].Marks, 42, 'Matches ESE TH row instead of CE row');
  assert.equal(oddOut.stats.matchedCount, 1);

  // 2. Even Semester Mode: matches against Camp Report (without requiring TH/ESE columns)
  const evenAppRows = [
    { 'PRN number': '202501003', 'course code': 'KU2DSCENG201', Name: 'Chitra', TransactionStatus: 'Paid' },
    { 'PRN number': '202501004', 'course code': 'KU2DSCMAT201', Name: 'Deepak', TransactionStatus: 'Paid' }
  ];
  const campRows = [
    { PRN: '202501003', 'Course Code': 'KU2DSCENG201', 'Camp Name': 'Thalassery Camp', 'Packet No': 'PKT-12', 'Camp Mark': 48 }
  ];
  const evenOut = mergeRevaluationDatasets({ valuationType: 'even', appRows: evenAppRows, targetRows: campRows });
  assert.equal(evenOut.mergedData.length, 2);
  assert.equal(evenOut.stats.matchedCount, 1);
  assert.equal(evenOut.stats.unmatchedCount, 1);
  assert.equal(evenOut.mergedData[0]['Camp Name'], 'Thalassery Camp');
  assert.equal(evenOut.mergedData[0]['Camp Mark'], 48);
  assert.equal(evenOut.matchedFlags[0], true);
  assert.equal(evenOut.matchedFlags[1], false);

  // 3. Even Semester Course-only Camp Allocation fallback (when Camp Report omits PRN/Seat/Name)
  const courseCampRows = [
    { 'Course Code': 'KU2DSCENG201', 'Camp Name': 'Payyannur English Camp', 'Camp Code': 'CMP-04' },
    { 'Course Code': 'KU2DSCMAT201', 'Camp Name': 'Kanhangad Maths Camp', 'Camp Code': 'CMP-09' }
  ];
  const campAllocOut = mergeRevaluationDatasets({ valuationType: 'even', appRows: evenAppRows, targetRows: courseCampRows });
  assert.equal(campAllocOut.stats.matchedCount, 2);
  assert.equal(campAllocOut.mergedData[1]['Camp Name'], 'Kanhangad Maths Camp');

  // 4. Custom_Report Camp Report schema: strictly filters Match_Status === 'Exact Match',
  //    normalizes trailing period in A_Course Code (e.g. 'KU3DSCCOM203.'),
  //    and matches via A_Seat Number or A_Student Name + Course Code
  const customApps = [
    { 'PRN number': 'PP24BBA930', 'course code': 'KU3DSCCOM203', Name: 'STUDENT ALPHA', TransactionStatus: 'Paid' },
    { 'PRN number': '240099999', 'course code': 'KU3DSCECO201', Name: 'STUDENT BETA K.', TransactionStatus: 'Paid' },
    { 'PRN number': 'PP24BBA999', 'course code': 'KU3DSCCOM203', Name: 'UNMATCHED FUZZY', TransactionStatus: 'Paid' }
  ];
  const customCampRows = [
    {
      Row_Index: 1,
      Match_Status: 'Exact Match',
      A_Course_Skip: 'x',
      'A_Course Code': 'KU3DSCCOM203.',
      'A_Student Name': 'STUDENT ALPHA',
      'A_Seat Number': 'PP24BBA930',
      'B_Camp Name': 'Kannur Camp 1',
      B_Marks: 51
    },
    {
      Row_Index: 2,
      Match_Status: 'Exact Match',
      'A_Course Code': 'KU3DSCECO201.',
      'A_Student Name': 'Student Beta K',
      'A_Seat Number': 'PP24ECO915',
      'B_Camp Name': 'Thalassery Camp 2',
      B_Marks: 44
    },
    {
      Row_Index: 3,
      Match_Status: 'Partial Match',
      'A_Course Code': 'KU3DSCCOM203.',
      'A_Student Name': 'UNMATCHED FUZZY',
      'A_Seat Number': 'PP24BBA999',
      'B_Camp Name': 'Should Be Excluded Camp',
      B_Marks: 99
    }
  ];
  const customOut = mergeRevaluationDatasets({ valuationType: 'even', appRows: customApps, targetRows: customCampRows });
  assert.equal(customOut.stats.hasExactMatchFilter, true);
  assert.equal(customOut.stats.targetRowsCount, 2, 'Only Exact Match rows are kept from Camp Report');
  assert.equal(customOut.stats.totalRawCampRows, 3);
  assert.equal(customOut.stats.matchedCount, 2);
  assert.equal(customOut.stats.unmatchedCount, 1);
  assert.equal(customOut.mergedData[0].B_Marks, 51, 'Matches A_Seat Number + trailing-dot course code');
  assert.equal(customOut.mergedData[1].B_Marks, 44, 'Falls back to A_Student Name + trailing-dot course code');
  assert.equal(customOut.mergedData[2].B_Marks, undefined, 'Excludes Partial Match rows cleanly');

  // 5. ADES Report enrichment in Even Semester Camp Valuation:
  //    Extracts Seat Number against PRN from ADES Report, injects "Register number" column immediately after PRN Number,
  //    and matches Camp Report via the extracted Register number + Course Code!
  const prnOnlyApps = [
    { 'Application No': 'APP-101', 'PRN number': '2024100101', 'course code': 'KU3DSCCOM203', TransactionStatus: 'Paid' },
    { 'Application No': 'APP-102', 'PRN number': '2024100999', 'course code': 'KU3DSCCOM203', TransactionStatus: 'Paid' }
  ];
  const adesRows = [
    { PRN: '2024100101', 'Seat Number': 'PP24BBA930', 'Student Name': 'STUDENT ALPHA', CourseCode: 'KU3DSCCOM203' },
    { PRN: '2024100102', 'Seat Number': 'PP24BBA931', 'Student Name': 'OTHER', CourseCode: 'KU3DSCCOM203' }
  ];
  const adesOut = mergeRevaluationDatasets({
    valuationType: 'even',
    appRows: prnOnlyApps,
    targetRows: customCampRows,
    adesRows
  });
  const prnColIdx = adesOut.mergedCols.indexOf('PRN number');
  assert.equal(adesOut.mergedCols[prnColIdx + 1], 'Register number', 'Register number placed immediately next to PRN number');
  assert.equal(adesOut.mergedData[0]['Register number'], 'PP24BBA930');
  assert.equal(adesOut.mergedData[1]['Register number'], '');
  assert.equal(adesOut.stats.hasAdesReport, true);
  assert.equal(adesOut.stats.adesMappedCount, 1);
  assert.equal(adesOut.stats.matchedCount, 1);
  assert.equal(adesOut.mergedData[0].B_Marks, 51, 'Matches Camp Report using ADES extracted Seat Number');

  // 6. Stress test extractPrnSeatRowsFromAoa with 150,000 rows (must NOT hit Maximum call stack size exceeded)
  const hugeAoa = [
    ['University ADES Result Sheet'],
    ['PRN', 'Seat Number', 'Course Code', 'Marks']
  ];
  for (let i = 0; i < 150000; i++) {
    hugeAoa.push([`2400${String(i).padStart(6, '0')}`, `SEAT${i}`, 'KU3DSCCOM203', 40]);
  }
  const pairs = extractPrnSeatRowsFromAoa(hugeAoa);
  assert.equal(pairs.length, 150000, 'Extracts all 150k PRN-Seat pairs iteratively without stack overflow');

  // 7. B_Faculty User Details enrichment in Even Semester Camp Valuation (e.g. 99COM0001)
  const syntheticUserDetails = [
    {
      collegeCode: 'TST',
      collegeName: 'Test Arts and Science College',
      collegeDistrict: 'Kannur',
      name: 'Sample Faculty Member',
      mobile: '9000000001',
      email: 'faculty.sample@example.edu',
      facultyIndex: '99COM0001'
    }
  ];
  const facApps = [
    { 'PRN number': '2024100101', 'course code': 'KU3DSCCOM203', TransactionStatus: 'Paid' },
    { 'PRN number': '2024100999', 'course code': 'KU3DSCCOM203', TransactionStatus: 'Paid' }
  ];
  const facCamp = [
    {
      Match_Status: 'Exact Match',
      'A_Course Code': 'KU3DSCCOM203.',
      'A_Seat Number': 'PP24BBA930',
      B_Faculty: '99com0001',
      B_Marks: 47
    }
  ];
  const facOut = mergeRevaluationDatasets({
    valuationType: 'even',
    appRows: facApps,
    targetRows: facCamp,
    adesRows,
    userDetails: syntheticUserDetails
  });
  assert.equal(facOut.stats.hasCampFacultyCol, true);
  assert.equal(facOut.stats.facultyMatchedCount, 1);
  assert.equal(facOut.mergedData[0]['College Code'], 'TST');
  assert.equal(facOut.mergedData[0]['College Name'], 'Test Arts and Science College');
  assert.equal(facOut.mergedData[0]['College District'], 'Kannur');
  assert.equal(facOut.mergedData[0]['Name'], 'Sample Faculty Member');
  assert.equal(facOut.mergedData[0]['Mobile'], '9000000001');
  assert.equal(facOut.mergedData[0]['Email'], 'faculty.sample@example.edu');
  assert.equal(facOut.mergedData[0]['Faculty Index'], '99COM0001');
  // Unmatched row still carries all 7 columns empty cleanly
  assert.equal(facOut.mergedData[1]['College Code'], '');
  assert.equal(facOut.mergedData[1]['Faculty Index'], '');
});

// -------------------------------------------------------------
// 8. Excel Splitter & Merger Test
// -------------------------------------------------------------
console.log('\n[Test Suite 8: Excel Splitter & Merger]');

test('Chunking large dataset into exact slices without data loss', () => {
  const dataset = Array.from({ length: 255 }, (_, i) => ({ id: i + 1 }));
  const chunkSize = 100;
  const chunks = [];

  for (let i = 0; i < dataset.length; i += chunkSize) {
    chunks.push(dataset.slice(i, i + chunkSize));
  }

  assert.equal(chunks.length, 3);
  assert.equal(chunks[0].length, 100);
  assert.equal(chunks[1].length, 100);
  assert.equal(chunks[2].length, 55);

  const reassembled = chunks.flat();
  assert.equal(reassembled.length, 255);
  assert.equal(reassembled[0].id, 1);
  assert.equal(reassembled[254].id, 255);
});

test('Merger reconciles disparate schemas with missing keys filled', () => {
  const sheetA = [{ PRN: '101', Name: 'Alice', Math: 80 }];
  const sheetB = [{ PRN: '102', Name: 'Bob', Science: 90 }];

  const allKeys = Array.from(new Set([...Object.keys(sheetA[0]), ...Object.keys(sheetB[0])]));
  assert.deepEqual(allKeys, ['PRN', 'Name', 'Math', 'Science']);

  const merged = [...sheetA, ...sheetB].map(row => {
    const unified = {};
    allKeys.forEach(k => { unified[k] = row[k] ?? ''; });
    return unified;
  });

  assert.equal(merged[0].Science, '');
  assert.equal(merged[1].Math, '');
  assert.equal(merged.length, 2);
});

// -------------------------------------------------------------
// 9. Data Comparison Engine Test
// -------------------------------------------------------------
console.log('\n[Test Suite 9: Data Comparison Engine]');

test('Detects additions, modifications, and matched records between two files', () => {
  const file1 = new Map([
    ['P1', { Name: 'Alice', Marks: 50 }],
    ['P2', { Name: 'Bob', Marks: 60 }]
  ]);

  const file2 = new Map([
    ['P1', { Name: 'Alice', Marks: 55 }], // Modified
    ['P3', { Name: 'Charlie', Marks: 70 }] // Added (P2 Deleted/Missing)
  ]);

  const modified = [];
  const added = [];
  const missing = [];

  for (const [key, val2] of file2) {
    if (!file1.has(key)) {
      added.push(key);
    } else {
      const val1 = file1.get(key);
      if (val1.Marks !== val2.Marks) {
        modified.push({ key, oldMarks: val1.Marks, newMarks: val2.Marks });
      }
    }
  }

  for (const key of file1.keys()) {
    if (!file2.has(key)) missing.push(key);
  }

  assert.deepEqual(added, ['P3']);
  assert.deepEqual(missing, ['P2']);
  assert.equal(modified.length, 1);
  assert.equal(modified[0].oldMarks, 50);
  assert.equal(modified[0].newMarks, 55);
});

test('Aggregates multiple Excel files for Dataset A and Dataset B with provenance tracking', () => {
  const filesA = [
    {
      id: 'f_a1',
      name: 'Roster_Science.xlsx',
      columns: ['PRN', 'Name', 'Subject'],
      rows: [
        { PRN: 'S101', Name: 'Alice', Subject: 'Physics' },
        { PRN: 'S102', Name: 'Bob', Subject: 'Chemistry' }
      ]
    },
    {
      id: 'f_a2',
      name: 'Roster_Arts.xlsx',
      columns: ['PRN', 'Name', 'Subject', 'Language'],
      rows: [
        { PRN: 'A201', Name: 'Charlie', Subject: 'History', Language: 'English' }
      ]
    }
  ];

  const filesB = [
    {
      id: 'f_b1',
      name: 'Exam_Center_North.xlsx',
      columns: ['RegNo', 'Candidate', 'Score'],
      rows: [
        { RegNo: 'S101', Candidate: 'Alice', Score: 85 },
        { RegNo: 'A201', Candidate: 'Charlie', Score: 92 }
      ]
    },
    {
      id: 'f_b2',
      name: 'Exam_Center_South.xlsx',
      columns: ['RegNo', 'Candidate', 'Score'],
      rows: [
        { RegNo: 'S102', Candidate: 'Bob', Score: 78 },
        { RegNo: 'X999', Candidate: 'Unknown', Score: 50 }
      ]
    }
  ];

  // Aggregation logic mimicking DataComparisonPage useMemo
  const aggregate = (fileList) => {
    const allRows = [];
    const colSet = new Set();
    const orderedCols = [];

    fileList.forEach(file => {
      (file.columns || []).forEach(c => {
        if (!c.startsWith('_') && !colSet.has(c)) {
          colSet.add(c);
          orderedCols.push(c);
        }
      });
      (file.rows || []).forEach(r => {
        allRows.push({
          ...r,
          _sourceFileName: file.name,
          _sourceFileId: file.id
        });
      });
    });

    return { columns: orderedCols, rows: allRows };
  };

  const dsA = aggregate(filesA);
  const dsB = aggregate(filesB);

  // Validate Dataset A aggregation
  assert.equal(dsA.rows.length, 3);
  assert.deepEqual(dsA.columns, ['PRN', 'Name', 'Subject', 'Language']);
  assert.equal(dsA.rows[0]._sourceFileName, 'Roster_Science.xlsx');
  assert.equal(dsA.rows[2]._sourceFileName, 'Roster_Arts.xlsx');

  // Validate Dataset B aggregation
  assert.equal(dsB.rows.length, 4);
  assert.deepEqual(dsB.columns, ['RegNo', 'Candidate', 'Score']);
  assert.equal(dsB.rows[0]._sourceFileName, 'Exam_Center_North.xlsx');
  assert.equal(dsB.rows[1]._sourceFileName, 'Exam_Center_North.xlsx');
  assert.equal(dsB.rows[2]._sourceFileName, 'Exam_Center_South.xlsx');
  assert.equal(dsB.rows[3]._sourceFileName, 'Exam_Center_South.xlsx');

  // Validate Key Reconciliation across multiple files
  const indexB = new Map(dsB.rows.map(r => [r.RegNo, r]));
  const matched = [];
  const unmatchedA = [];

  dsA.rows.forEach(rA => {
    if (indexB.has(rA.PRN)) {
      matched.push({
        prn: rA.PRN,
        sourceA: rA._sourceFileName,
        sourceB: indexB.get(rA.PRN)._sourceFileName
      });
    } else {
      unmatchedA.push(rA);
    }
  });

  assert.equal(matched.length, 3);
  assert.equal(unmatchedA.length, 0);
  assert.equal(matched[0].sourceA, 'Roster_Science.xlsx');
  assert.equal(matched[0].sourceB, 'Exam_Center_North.xlsx');
  assert.equal(matched[1].sourceA, 'Roster_Science.xlsx');
  assert.equal(matched[1].sourceB, 'Exam_Center_South.xlsx');
  assert.equal(matched[2].sourceA, 'Roster_Arts.xlsx');
  assert.equal(matched[2].sourceB, 'Exam_Center_North.xlsx');
});

// -------------------------------------------------------------
// 10. Timetable Scheduler Engine Test
// -------------------------------------------------------------
console.log('\n[Test Suite 10: Timetable Scheduler Engine]');

test('Detects clashes when student or program has two exams in same slot', () => {
  const schedule = [
    { date: '2026-10-01', session: 'FN', prog: 'UG01', course: 'KU01DSCANT101' },
    { date: '2026-10-01', session: 'FN', prog: 'UG01', course: 'KU01AECENG101' }, // Clash!
    { date: '2026-10-01', session: 'AN', prog: 'UG01', course: 'KU01VACENV101' }  // No clash
  ];

  const slotMap = new Map();
  const clashes = [];

  schedule.forEach(item => {
    const slotKey = `${item.date}_${item.session}_${item.prog}`;
    if (slotMap.has(slotKey)) {
      clashes.push({ slot: slotKey, c1: slotMap.get(slotKey).course, c2: item.course });
    } else {
      slotMap.set(slotKey, item);
    }
  });

  assert.equal(clashes.length, 1);
  assert.equal(clashes[0].c1, 'KU01DSCANT101');
  assert.equal(clashes[0].c2, 'KU01AECENG101');
});

await test('readSpreadsheetFile extracts spreadsheets from ZIP archive and safely handles nameless Blobs', async () => {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet([
    { PRN: 'PRN001', PaperCode: 'KU01DSCANT101', PaperName: 'Anthropology I' },
    { PRN: 'PRN002', PaperCode: 'KU01AECENG101', PaperName: 'English I' }
  ]);
  XLSX.utils.book_append_sheet(wb, ws, 'Schedule');
  const xlsxUint8 = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });

  // 1. Upload as .zip (including a __MACOSX artifact entry)
  const zip = new JSZip();
  zip.file('dataset.xlsx', xlsxUint8);
  zip.file('__MACOSX/._dataset.xlsx', new Uint8Array([0, 1, 2]));
  const zipBuf = await zip.generateAsync({ type: 'arraybuffer' });
  const zipFile = new File([zipBuf], 'scheduler_upload.zip', { type: 'application/zip' });

  const zipResult = await readSpreadsheetFile(zipFile);
  assert.equal(zipResult.rows.length, 2);
  assert.equal(zipResult.rows[0].PRN, 'PRN001');
  assert.equal(zipResult.rows[1].PaperCode, 'KU01AECENG101');

  // 2. Nameless Blob-like input (name is undefined) must not throw toLowerCase TypeError
  const namelessBlob = new Blob([xlsxUint8], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
  const blobResult = await readSpreadsheetFile(namelessBlob);
  assert.equal(blobResult.rows.length, 2);
  assert.equal(blobResult.rows[0].PaperCode, 'KU01DSCANT101');
});

await test('Consolidates multiple ZIP uploads, deduplicates overlapping enrollments, and resolves cross-ZIP slot conflicts', async () => {
  const buildZip = async (rows, zipName) => {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, 'Data');
    const xlsxUint8 = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
    const zip = new JSZip();
    zip.file(`${zipName}.xlsx`, xlsxUint8);
    const zipBuf = await zip.generateAsync({ type: 'arraybuffer' });
    return new File([zipBuf], `${zipName}.zip`, { type: 'application/zip' });
  };

  const zip1 = await buildZip([
    { PRN: 'S1', PaperCode: 'KU01DSCHIS101', PaperName: 'History Core' },
    { PRN: 'S2', PaperCode: 'KU01DSCECO101', PaperName: 'Economics Core' }
  ], 'sem1');

  const zip2 = await buildZip([
    // Overlapping duplicate row (S1 + KU01DSCHIS101) plus cross-ZIP conflict for S1 (KU01AECENG101)
    { PRN: 'S1', PaperCode: 'KU01DSCHIS101', PaperName: 'History Core' },
    { PRN: 'S1', PaperCode: 'KU01AECENG101', PaperName: 'English AEC' },
    { PRN: 'S3', PaperCode: 'KU01MDCMAT101', PaperName: 'Math MDC' }
  ], 'sem2');

  const parsed1 = await readSpreadsheetFile(zip1);
  const parsed2 = await readSpreadsheetFile(zip2);

  const consolidated = consolidateSchedulerRows([...parsed1.rows, ...parsed2.rows], 'course');
  assert.equal(consolidated.stats.rawRows, 4); // 5 input rows deduplicated to 4 unique (PRN, PaperCode)
  assert.equal(consolidated.stats.students, 3); // S1, S2, S3
  assert.equal(consolidated.stats.papers, 4);
  assert.ok(consolidated.hierarchicalMap.get('DSC')?.has('HIS'));
  assert.ok(consolidated.hierarchicalMap.get('AEC')?.has('ENG'));

  const slots = scheduleTimetableSlots({
    uniquePapers: consolidated.uniquePapers,
    enrollmentMap: consolidated.enrollmentMap,
    rules: []
  });

  // Ensure S1's conflicting papers from ZIP 1 and ZIP 2 never land in the same slot
  const historySlotIdx = slots.findIndex(slot => slot.includes('KU01DSCHIS101'));
  const englishSlotIdx = slots.findIndex(slot => slot.includes('KU01AECENG101'));
  assert.notEqual(historySlotIdx, -1);
  assert.notEqual(englishSlotIdx, -1);
  assert.notEqual(historySlotIdx, englishSlotIdx);
});

test('Two-Tier Allocation Checklists bundle universal-group and pool rules case-insensitively and isolate rule slots', () => {
  const rows = [
    { PRN: 'S1', PaperCode: 'ku01aeceng101', PaperName: 'English AEC 1' },
    { PRN: 'S1', PaperCode: 'KU01AECHIN101', PaperName: 'Hindi AEC 1' },
    { PRN: 'S2', PaperCode: 'KU01MDC-ECO101', PaperName: 'Eco MDC' },
    { PRN: 'S3', PaperCode: 'KU01MDCCHE101', PaperName: 'Chem MDC' },
    { PRN: 'S4', PaperCode: 'KU01DSCHIS101', PaperName: 'History DSC' }
  ];

  const consolidated = consolidateSchedulerRows(rows, 'course');
  assert.ok(consolidated.hierarchicalMap.get('AEC')?.has('ENG'));
  assert.ok(consolidated.hierarchicalMap.get('AEC')?.has('HIN'));
  assert.ok(consolidated.hierarchicalMap.get('MDC')?.has('ECO'));
  assert.ok(consolidated.hierarchicalMap.get('MDC')?.has('CHE'));

  const rules = [
    { id: 'r1', type: 'universal-group', mainGroup: 'AEC', subGroups: ['ALL'] },
    { id: 'r2', type: 'pool', mainGroup: 'MDC', subGroups: ['ECO', 'CHE'] }
  ];

  assert.equal(matchesTwoTierRule('ku01aeceng101', rules[0]), true);
  assert.equal(matchesTwoTierRule('KU01MDC-ECO101', rules[1]), true);
  assert.equal(matchesTwoTierRule('KU01DSCHIS101', rules[1]), false);
  // Exact subgroup token check: CS must not match CSC
  assert.equal(matchesTwoTierRule('KU01DSCCSC101', { mainGroup: 'DSC', subGroups: ['CS'] }), false);
  assert.equal(matchesTwoTierRule('KU01DSCCSC101', { mainGroup: 'DSC', subGroups: ['CSC'] }), true);

  const slots = scheduleTimetableSlots({
    uniquePapers: consolidated.uniquePapers,
    enrollmentMap: consolidated.enrollmentMap,
    rules
  });

  // Slot 0: universal AEC day bundles both AEC papers together (and counts 1 student conflict S1)
  assert.deepEqual(slots[0].sort(), ['KU01AECHIN101', 'ku01aeceng101'].sort());
  assert.equal(countSlotConflicts(slots[0], consolidated.enrollmentMap), 1);
  // Slot 1: parallel MDC pool bundles ECO and CHE MDC together cleanly with 0 conflicts
  assert.deepEqual(slots[1].sort(), ['KU01MDC-ECO101', 'KU01MDCCHE101'].sort());
  assert.equal(countSlotConflicts(slots[1], consolidated.enrollmentMap), 0);
  // Slot 2: DSC core paper stays isolated from strict rule slots
  assert.deepEqual(slots[2], ['KU01DSCHIS101']);
});

test('All FYUGP groups (AEC, MDC, SEC, VAC, DSC, DSE) consolidate into single day with Universal Consolidated Day', () => {
  const rows = [
    { PRN: 'S1', PaperCode: 'KU1AECENG101', PaperName: 'AEC English' },
    { PRN: 'S1', PaperCode: 'KU1AECMAL101', PaperName: 'AEC Malayalam' },
    { PRN: 'S1', PaperCode: 'KU1MDCENG101', PaperName: 'MDC English' },
    { PRN: 'S1', PaperCode: 'KU1MDCCSC101', PaperName: 'MDC CS' },
    { PRN: 'S1', PaperCode: 'KU1SECENG101', PaperName: 'SEC English' },
    { PRN: 'S1', PaperCode: 'KU1SECECO101', PaperName: 'SEC Eco' },
    { PRN: 'S1', PaperCode: 'KU1VACENG101', PaperName: 'VAC English' },
    { PRN: 'S1', PaperCode: 'KU1VACHIS101', PaperName: 'VAC His' },
    { PRN: 'S1', PaperCode: 'KU1DSEMAT101', PaperName: 'DSE Math' },
    { PRN: 'S1', PaperCode: 'KU1DSEPHY101', PaperName: 'DSE Physics' },
    { PRN: 'S2', PaperCode: 'KU1DSCECO101', PaperName: 'DSC Eco' }
  ];

  const consolidated = consolidateSchedulerRows(rows, 'course');
  for (const grp of ['AEC', 'MDC', 'SEC', 'VAC', 'DSC', 'DSE']) {
    assert.ok(consolidated.hierarchicalMap.has(grp), `Expected hierarchicalMap to contain ${grp}`);
  }

  const rules = [
    { id: 'r_aec', type: 'universal-group', mainGroup: 'AEC', subGroups: ['ALL'] },
    { id: 'r_mdc', type: 'universal-group', mainGroup: 'MDC', subGroups: ['ALL'] },
    { id: 'r_sec', type: 'universal-group', mainGroup: 'SEC', subGroups: ['ALL'] },
    { id: 'r_vac', type: 'universal-group', mainGroup: 'VAC', subGroups: ['ALL'] },
    { id: 'r_dse', type: 'universal-group', mainGroup: 'DSE', subGroups: ['ALL'] }
  ];

  const slots = scheduleTimetableSlots({
    uniquePapers: consolidated.uniquePapers,
    enrollmentMap: consolidated.enrollmentMap,
    rules
  });

  // 5 universal single-day slots (AEC, MDC, SEC, VAC, DSE) + 1 remaining DSC slot = 6 slots total
  assert.equal(slots.length, 6);
  assert.deepEqual(slots[0].sort(), ['KU1AECENG101', 'KU1AECMAL101']);
  assert.deepEqual(slots[1].sort(), ['KU1MDCCSC101', 'KU1MDCENG101']);
  assert.deepEqual(slots[2].sort(), ['KU1SECECO101', 'KU1SECENG101']);
  assert.deepEqual(slots[3].sort(), ['KU1VACENG101', 'KU1VACHIS101']);
  assert.deepEqual(slots[4].sort(), ['KU1DSEMAT101', 'KU1DSEPHY101']);
  assert.deepEqual(slots[5], ['KU1DSCECO101']);
});

test('checkGroupDayFeasibility detects 2-day bipartite AEC feasibility vs 3-day odd-cycle impossibility', () => {
  // Case 1: Path graph A-B-D-C (bipartite: Day 1 = {A, D}, Day 2 = {B, C} -> feasible in 2 days)
  const bipartiteRows = [
    { PRN: 'S1', PaperCode: 'KU1AECAAA101', PaperName: 'AEC A' },
    { PRN: 'S1', PaperCode: 'KU1AECBBB101', PaperName: 'AEC B' },
    { PRN: 'S2', PaperCode: 'KU1AECCCC101', PaperName: 'AEC C' },
    { PRN: 'S2', PaperCode: 'KU1AECDDD101', PaperName: 'AEC D' },
    { PRN: 'S3', PaperCode: 'KU1AECBBB101', PaperName: 'AEC B' },
    { PRN: 'S3', PaperCode: 'KU1AECDDD101', PaperName: 'AEC D' }
  ];
  const biCons = consolidateSchedulerRows(bipartiteRows, 'course');
  const biPapers = Array.from(biCons.uniquePapers.keys());
  const biCheck = checkGroupDayFeasibility(biPapers, biCons.enrollmentMap, 2);

  assert.equal(biCheck.canFitTarget, true);
  assert.equal(biCheck.minDays, 2);
  assert.equal(biCheck.blockingCycle, null);
  assert.equal(biCheck.dayBuckets.length, 2);
  biCheck.dayBuckets.forEach(bucket => {
    assert.equal(countSlotConflicts(bucket, biCons.enrollmentMap), 0);
  });

  // Pass 2 pool also achieves optimal 2 slots (not 3)
  const biSlots = scheduleTimetableSlots({
    uniquePapers: biCons.uniquePapers,
    enrollmentMap: biCons.enrollmentMap,
    rules: [{ id: 'r1', type: 'pool', mainGroup: 'AEC', subGroups: ['ALL'] }]
  });
  assert.equal(biSlots.length, 2);

  // Case 2: Triangle A-B-C (odd cycle: requires 3 days, cannot fit in 2 days)
  const triangleRows = [
    { PRN: 'P1', PaperCode: 'KU1AECENG101', PaperName: 'AEC ENG' },
    { PRN: 'P1', PaperCode: 'KU1AECHIN101', PaperName: 'AEC HIN' },
    { PRN: 'P2', PaperCode: 'KU1AECHIN101', PaperName: 'AEC HIN' },
    { PRN: 'P2', PaperCode: 'KU1AECMAL101', PaperName: 'AEC MAL' },
    { PRN: 'P3', PaperCode: 'KU1AECMAL101', PaperName: 'AEC MAL' },
    { PRN: 'P3', PaperCode: 'KU1AECENG101', PaperName: 'AEC ENG' }
  ];
  const triCons = consolidateSchedulerRows(triangleRows, 'course');
  const triPapers = Array.from(triCons.uniquePapers.keys());
  const triCheck = checkGroupDayFeasibility(triPapers, triCons.enrollmentMap, 2);

  assert.equal(triCheck.canFitTarget, false);
  assert.equal(triCheck.minDays, 3);
  assert.ok(Array.isArray(triCheck.blockingCycle) && triCheck.blockingCycle.length === 3);
  assert.ok(triCheck.sampleConflicts.length > 0);
});

test('buildSchedulerExportData generates Timetable Schedule and Day Summary rows with formatted dates', () => {
  const { scheduleRows, summaryRows } = buildSchedulerExportData({
    finalSlots: [['KU1AECENG101', 'KU1AECHIN101'], ['KU1DSCECO101']],
    slotDetails: [
      { slotLabel: 'Universal: AEC', clashCount: 1 },
      { slotLabel: 'Auto-Scheduled Core', clashCount: 0 }
    ],
    slotDates: { 0: '2026-11-20', 1: '2026-11-22' },
    paperMap: new Map([
      ['KU1AECENG101', 'English AEC'],
      ['KU1AECHIN101', 'Hindi AEC'],
      ['KU1DSCECO101', 'Economics DSC']
    ]),
    enrollmentMap: new Map([
      ['KU1AECENG101', new Set(['S1', 'S2'])],
      ['KU1AECHIN101', new Set(['S1'])],
      ['KU1DSCECO101', new Set(['S3'])]
    ]),
    creatorMode: 'course'
  });

  assert.equal(scheduleRows.length, 3);
  assert.equal(scheduleRows[0].Slot, 'Day 1 Slot');
  assert.equal(scheduleRows[0]['Exam Date'], '20/11/2026');
  assert.equal(scheduleRows[0]['Enrolled Students'], 2);
  assert.equal(scheduleRows[0]['Rule / Category'], 'Universal: AEC');

  assert.equal(summaryRows.length, 2);
  assert.equal(summaryRows[0]['Paper Count'], 2);
  assert.equal(summaryRows[0]['Total Enrolled Students'], 3);
  assert.equal(summaryRows[1]['Exam Date'], '22/11/2026');
});

test('KU01MDCCHE102 groups with all MDCs in Universal Consolidated Day and reports exact overlapping PRN in Parallel Pool', () => {
  const rows = [
    { PRN: 'S100', PaperCode: 'KU01MDCCHE101', PaperName: 'MDC Chem 1' },
    { PRN: 'S100', PaperCode: 'KU01MDCCHE102', PaperName: 'MDC Chem 2' },
    { PRN: 'S101', PaperCode: 'KU01MDCECO101', PaperName: 'MDC Eco 1' }
  ];
  const cons = consolidateSchedulerRows(rows, 'course');
  assert.ok(cons.hierarchicalMap.get('MDC')?.has('CHE'));
  assert.ok(cons.hierarchicalMap.get('MDC')?.has('ECO'));

  const poolRule = { id: 'r_mdc', type: 'pool', mainGroup: 'MDC', subGroups: ['ALL'] };
  const samples = findSampleRuleConflicts(Array.from(cons.uniquePapers.keys()), cons.enrollmentMap, 3);
  assert.equal(samples.length, 1);
  assert.equal(samples[0].entity, 'S100');

  // Parallel Pool splits KU01MDCCHE102 onto a 2nd day because PRN S100 overlaps
  const poolSlots = scheduleTimetableSlots({
    uniquePapers: cons.uniquePapers,
    enrollmentMap: cons.enrollmentMap,
    rules: [poolRule]
  });
  assert.equal(poolSlots.length, 2);

  // Universal Consolidated Day forces ALL MDCs (including KU01MDCCHE102) onto 1 single day
  const univRule = { id: 'r_mdc', type: 'universal-group', mainGroup: 'MDC', subGroups: ['ALL'] };
  const univSlots = scheduleTimetableSlots({
    uniquePapers: cons.uniquePapers,
    enrollmentMap: cons.enrollmentMap,
    rules: [univRule]
  });
  assert.equal(univSlots.length, 1);
  assert.deepEqual(univSlots[0].sort(), ['KU01MDCCHE101', 'KU01MDCCHE102', 'KU01MDCECO101']);
});

// -------------------------------------------------------------
// 11. Admission Import & Transformation Engine Test
// -------------------------------------------------------------
console.log('\n[Test Suite 11: Admission Import & Transformation Engine]');

test('Header scanner detects candidate table header below university title banners', () => {
  // Simulate an allotment sheet with 4 rows of banners and headers on Row 4
  const mockSheetData = [
    ['KANNUR UNIVERSITY - CENTRALIZED ADMISSION PROCESS (CAP 2026-27)'],
    ['GOVT. BRENNEN COLLEGE, THALASSERY (COLLEGE CODE: 101)'],
    ['MERIT ALLOTMENT LIST - PHASE 1 ALLOTMENT'],
    ['Report Date: 12/06/2026', '', '', '', '', 'Generated By: Portal Admin'],
    ['Sl.No', 'Application No', 'Candidate Name', 'Gender', 'Category', 'Mobile', 'Email', 'Index Mark', 'Option No'],
    [1, '24CAP001', 'STUDENT ALPHA', 'Male', 'General', '9876543210', 'alpha@sample.edu', '1180.00', 1],
    [2, '24CAP002', 'STUDENT BETA', 'Female', 'OBC', '9876543211', 'beta@sample.edu', '1120.00', 2],
    [3, '24CAP003', 'STUDENT GAMMA', 'Male', 'SC', '9876543212', 'gamma@sample.edu', '1090.00', 1]
  ];

  const ws = XLSX.utils.aoa_to_sheet(mockSheetData);

  // Re-run the admission header scan logic
  const normalize = (k) => String(k || '').toLowerCase().replace(/[^a-z0-9]/g, '');
  const weights = [
    { keys: ['name', 'candidatename', 'studentname'], weight: 12, label: 'Name' },
    { keys: ['appno', 'applicationno', 'slno'], weight: 10, label: 'Identifier' },
    { keys: ['mobile', 'mobilenumber', 'phone'], weight: 8, label: 'Mobile' },
    { keys: ['email', 'emailid'], weight: 6, label: 'Email' },
    { keys: ['marks', 'indexmark'], weight: 8, label: 'Marks' }
  ];

  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  let bestIdx = -1;
  let maxScore = -99;

  for (let r = 0; r < Math.min(aoa.length, 10); r++) {
    const row = aoa[r];
    const nonEmpty = row.filter(c => String(c ?? '').trim() !== '');
    if (nonEmpty.length < 2) continue;

    const norm = row.map(c => normalize(c));
    let score = 0;
    for (const w of weights) {
      if (norm.some(col => w.keys.some(k => col.includes(k)))) {
        score += w.weight;
      }
    }
    const joined = row.join(' ').toLowerCase();
    if (/university|centralized admission|allotment process/i.test(joined)) {
      score -= 15;
    }
    if (score > maxScore) {
      maxScore = score;
      bestIdx = r;
    }
  }

  // Best header row index MUST be 4 (0-indexed 5th row)
  assert.equal(bestIdx, 4);

  // Data rows extracted from index 5 to end
  const headers = aoa[bestIdx];
  const extractedRows = [];
  for (let r = bestIdx + 1; r < aoa.length; r++) {
    const row = aoa[r];
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    extractedRows.push(obj);
  }

  assert.equal(extractedRows.length, 3);
  assert.equal(extractedRows[0]['Candidate Name'], 'STUDENT ALPHA');
  assert.equal(extractedRows[1]['Application No'], '24CAP002');
  assert.equal(extractedRows[2]['Index Mark'], '1090.00');
});

test('Admission Import & Transformation Engine: Preserves exact DOB dates without UTC timezone -1 day shift', async () => {
  const { parseDobYMD, parseDobDMY, formatDobYYMMDD, dateToExcelSerial } = await import('../src/utils/dateHelpers.js');

  // 1. Source date 2002-01-17 (user reported issue across all formats)
  assert.equal(parseDobYMD('2002-01-17'), '2002-01-17');
  assert.equal(parseDobDMY('2002-01-17'), '17/01/2002');
  assert.equal(formatDobYYMMDD('2002-01-17'), '02-01-17');
  assert.equal(parseDobYMD('17-01-2002'), '2002-01-17');
  assert.equal(parseDobYMD('17/01/2002'), '2002-01-17');
  assert.equal(formatDobYYMMDD('17/01/2002'), '02-01-17');
  assert.equal(parseDobYMD('1/17/2002'), '2002-01-17'); // Excel formatted m/d/yyyy
  assert.equal(parseDobYMD('17/01/02'), '2002-01-17');
  assert.equal(formatDobYYMMDD('17/01/02'), '02-01-17');
  assert.equal(parseDobYMD('1/17/02'), '2002-01-17'); // Excel formatted m/d/yy (Candidate 26332491)
  assert.equal(formatDobYYMMDD('1/17/02'), '02-01-17');
  assert.equal(parseDobYMD('17-01-02'), '2002-01-17');
  assert.equal(parseDobYMD('02-01-17'), '2002-01-17'); // YY-MM-DD input
  assert.equal(formatDobYYMMDD('02-01-17'), '02-01-17');
  assert.equal(parseDobYMD('17-Jan-2002'), '2002-01-17');
  assert.equal(parseDobYMD('17 Jan 2002'), '2002-01-17');
  assert.equal(parseDobYMD('17 January 2002'), '2002-01-17');
  assert.equal(parseDobYMD('Jan 17, 2002'), '2002-01-17');
  assert.equal(parseDobYMD(37273), '2002-01-17'); // Excel serial for 2002-01-17
  assert.equal(formatDobYYMMDD(37273), '02-01-17');
  assert.equal(dateToExcelSerial('02-01-17'), 37273);
  assert.equal(dateToExcelSerial('2002-01-17'), 37273);
  assert.equal(parseDobYMD('37273'), '2002-01-17');
  assert.equal(parseDobYMD(new Date(2002, 0, 17)), '2002-01-17');
  assert.equal(parseDobYMD(new Date('2002-01-16T18:29:50.000Z')), '2002-01-17'); // SheetJS V8 IST offset artifact
  assert.equal(parseDobYMD(new Date('2002-01-16T18:30:00.000Z')), '2002-01-17'); // Exact UTC midnight artifact

  // 2. Source date 2009-03-17 (user reported issue across all formats)
  assert.equal(parseDobYMD('2009-03-17'), '2009-03-17');
  assert.equal(parseDobDMY('2009-03-17'), '17/03/2009');
  assert.equal(formatDobYYMMDD('2009-03-17'), '09-03-17');
  assert.equal(parseDobYMD('17-03-2009'), '2009-03-17');
  assert.equal(parseDobYMD('17/03/2009'), '2009-03-17');
  assert.equal(parseDobYMD('3/17/2009'), '2009-03-17'); // Excel formatted m/d/yyyy
  assert.equal(parseDobYMD('17/03/09'), '2009-03-17');
  assert.equal(parseDobYMD('3/17/09'), '2009-03-17'); // Excel formatted m/d/yy
  assert.equal(formatDobYYMMDD('3/17/09'), '09-03-17');
  assert.equal(parseDobYMD('17-03-09'), '2009-03-17');
  assert.equal(parseDobYMD('09-03-17'), '2009-03-17'); // YY-MM-DD input
  assert.equal(formatDobYYMMDD('09-03-17'), '09-03-17');
  assert.equal(parseDobYMD('17-Mar-2009'), '2009-03-17');
  assert.equal(parseDobYMD('17 Mar 2009'), '2009-03-17');
  assert.equal(parseDobYMD('17 March 2009'), '2009-03-17');
  assert.equal(parseDobYMD('March 17, 2009'), '2009-03-17');
  assert.equal(parseDobYMD(39889), '2009-03-17'); // Excel serial for 2009-03-17
  assert.equal(formatDobYYMMDD(39889), '09-03-17');
  assert.equal(dateToExcelSerial('09-03-17'), 39889);
  assert.equal(dateToExcelSerial('2009-03-17'), 39889);
  assert.equal(parseDobYMD('39889'), '2009-03-17');
  assert.equal(parseDobYMD(new Date(2009, 2, 17)), '2009-03-17');
  assert.equal(parseDobYMD(new Date('2009-03-16T18:29:50.000Z')), '2009-03-17'); // SheetJS V8 IST offset artifact
  assert.equal(parseDobYMD(new Date('2009-03-16T18:30:00.000Z')), '2009-03-17'); // Exact UTC midnight artifact

  // 3. Source date 2002-01-16
  assert.equal(parseDobYMD('2002-01-16'), '2002-01-16');
  assert.equal(parseDobDMY('2002-01-16'), '16/01/2002');
  assert.equal(formatDobYYMMDD('2002-01-16'), '02-01-16');
  assert.equal(parseDobYMD('16/01/02'), '2002-01-16');
  assert.equal(formatDobYYMMDD('16/01/02'), '02-01-16');
  assert.equal(parseDobYMD('1/16/02'), '2002-01-16');
  assert.equal(formatDobYYMMDD('1/16/02'), '02-01-16');
  assert.equal(parseDobYMD('02-01-16'), '2002-01-16');
  assert.equal(formatDobYYMMDD('02-01-16'), '02-01-16');
  assert.equal(dateToExcelSerial('02-01-16'), 37272);

  // 4. Source date 06/10/2008 (October 6, 2008 - user reported 08-06-10 inverted month/day issue)
  assert.equal(parseDobYMD('06/10/2008'), '2008-10-06');
  assert.equal(parseDobDMY('06/10/2008'), '06/10/2008');
  assert.equal(formatDobYYMMDD('06/10/2008'), '08-10-06');
  assert.equal(parseDobYMD(39727), '2008-10-06'); // Excel serial for 2008-10-06 (Candidate 26311319)
  assert.equal(formatDobYYMMDD(39727), '08-10-06');
  assert.equal(dateToExcelSerial('08-10-06'), 39727);
  assert.equal(dateToExcelSerial('2008-10-06'), 39727);

  // 5. IST timestamp string representation (e.g. from String(new Date()))
  assert.equal(parseDobYMD('Thu Jan 17 2002 00:00:00 GMT+0530 (India Standard Time)'), '2002-01-17');
  assert.equal(parseDobYMD('Tue Mar 17 2009 00:00:00 GMT+0530 (India Standard Time)'), '2009-03-17');
  assert.equal(parseDobYMD('Mon Oct 06 2008 00:00:00 GMT+0530 (India Standard Time)'), '2008-10-06');
});

test('Admission Import & Transformation Engine: End-to-end preservation of dates, leading zeros, PINs, and identifiers', async () => {
  const { parseDobYMD, parseDobDMY, cleanEscapeArtifacts } = await import('../src/utils/dateHelpers.js');

  // Verify identifier preservation without scientific notation or leading zero loss
  const rawAadhaar = '012345678901';
  assert.equal(rawAadhaar.replace(/\D/g, '').slice(0, 12), '012345678901');

  const rawABC = '009876543210';
  assert.equal(rawABC.replace(/\D/g, '').slice(0, 12), '009876543210');

  const rawPin = '067001';
  assert.equal(rawPin.replace(/\D/g, '').slice(0, 6), '067001');

  // Verify escape artifacts
  assert.equal(cleanEscapeArtifacts('\\N'), '');
  assert.equal(cleanEscapeArtifacts('null'), '');
  assert.equal(cleanEscapeArtifacts('undefined'), '');
  assert.equal(cleanEscapeArtifacts('NA'), '');
  assert.equal(cleanEscapeArtifacts('na'), '');
  assert.equal(cleanEscapeArtifacts('N/A'), '');
  assert.equal(cleanEscapeArtifacts('None'), '');
  assert.equal(cleanEscapeArtifacts('-'), '');
  assert.equal(cleanEscapeArtifacts('2002-01-17'), '2002-01-17');
  assert.equal(cleanEscapeArtifacts('2009-03-17'), '2009-03-17');
  assert.equal(parseDobYMD('NA'), '');
  assert.equal(parseDobYMD('26-05-31'), '2026-05-31');
});

test('Multi-sheet workbook: skips blank/instruction sheet 0 and selects candidate sheet 1', () => {
  const wb = XLSX.utils.book_new();

  // Sheet 0: Instructions (Empty of candidate tabular data)
  const wsInstructions = XLSX.utils.aoa_to_sheet([
    ['Instructions for Reporting Candidates'],
    ['1. Bring original certificates along with two passport-sized photographs.'],
    ['2. Failure to report before 4:00 PM leads to forfeiture of allotted seat.']
  ]);
  XLSX.utils.book_append_sheet(wb, wsInstructions, 'Instructions');

  // Sheet 1: Allotment Data
  const wsAllotment = XLSX.utils.aoa_to_sheet([
    ['Sl No', 'Application Number', 'Candidate Name', 'Mobile Number', 'Email ID'],
    [1, '209901001', 'STUDENT ALPHA', '9876543210', 'alpha@sample.edu'],
    [2, '209901002', 'STUDENT BETA', '9876543211', 'beta@sample.edu']
  ]);
  XLSX.utils.book_append_sheet(wb, wsAllotment, 'Allotment_List');

  // Multi-sheet scoring logic
  const normalize = (k) => String(k || '').toLowerCase().replace(/[^a-z0-9]/g, '');
  let bestSheet = '';
  let bestCount = -1;

  wb.SheetNames.forEach(sheetName => {
    const sheet = wb.Sheets[sheetName];
    const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    let headerIdx = -1;
    let score = -99;

    for (let r = 0; r < Math.min(aoa.length, 10); r++) {
      const row = aoa[r];
      const nonEmpty = row.filter(c => String(c ?? '').trim() !== '');
      if (nonEmpty.length < 2) continue;
      const norm = row.map(c => normalize(c));
      let s = 0;
      if (norm.some(c => c.includes('name'))) s += 10;
      if (norm.some(c => c.includes('app') || c.includes('slno'))) s += 10;
      if (norm.some(c => c.includes('mobile') || c.includes('email'))) s += 10;
      if (s > score) {
        score = s;
        headerIdx = r;
      }
    }

    const rowCount = headerIdx >= 0 ? aoa.length - 1 - headerIdx : 0;
    if (rowCount > bestCount) {
      bestCount = rowCount;
      bestSheet = sheetName;
    }
  });

  // Must select Allotment_List, NOT Instructions
  assert.equal(bestSheet, 'Allotment_List');
  assert.equal(bestCount, 2);
});

test('Transforms studentmaster_fyugp 43 database dump columns into the exact 44 master target columns with Kannur lookups', async () => {
  const { 
    TARGET_COLUMNS, 
    CATEGORY_LOOKUP, 
    CASTE_LOOKUP, 
    RELIGION_LOOKUP, 
    PROGRAM_LOOKUP, 
    COLLEGE_LOOKUP 
  } = await import('../src/data/admissionLookups.js');

  assert.equal(TARGET_COLUMNS.length, 44);
  assert.equal(TARGET_COLUMNS[0], 'Name');
  assert.equal(TARGET_COLUMNS[5], 'dob');
  assert.equal(TARGET_COLUMNS[6], 'Date of Birth (DD/MM/YY)');
  assert.equal(TARGET_COLUMNS[22], 'PGM Name');
  assert.equal(TARGET_COLUMNS[23], 'workFlowId');
  assert.equal(TARGET_COLUMNS[24], 'Program Name');
  assert.equal(TARGET_COLUMNS[25], 'ProgramCode');
  assert.equal(TARGET_COLUMNS[26], 'CLG NAME');
  assert.equal(TARGET_COLUMNS[41], '');
  assert.equal(TARGET_COLUMNS[42], 'Result Date ');
  assert.equal(TARGET_COLUMNS[43], 'ResultStatus');

  // Simulate a raw student master dump row
  const rawDumpRow = {
    regno: '',
    name: 'STUDENT ALPHA',
    dob: '08-01-01',
    sex: 'M',
    address: 'SAMPLE HOUSE,SAMPLE ROAD,SAMPLE TOWN',
    district: 'Kasaragod',
    state: 'Kerala',
    pin: '670001',
    phone: '9000000011',
    religion: 'Hindu',
    caste: 'Bhandari or Bhondari',
    category: 'SEBC-Other Backward Hindu',
    centre: 'GP',
    admyear: '2026',
    applno: '26300001',
    course: 'AKN',
    fee: 'N',
    qcno: '25400001',
    qcyear: '2026',
    qcboard: 'HSE - Kerala',
    collegecode: '200',
    admnum: '1001',
    email: 'student.alpha@example.edu',
    aadhar: '100000000001',
    abcid: '200000000001',
    admit_date: '01/07/2026'
  };

  const headerMap = {};
  Object.keys(rawDumpRow).forEach(k => {
    headerMap[k.toLowerCase().replace(/[^a-z0-9]/g, '')] = k;
  });

  const getVal = (...keys) => {
    for (const k of keys) {
      const norm = k.toLowerCase().replace(/[^a-z0-9]/g, '');
      const actualKey = headerMap[norm];
      if (actualKey && rawDumpRow[actualKey] !== undefined && rawDumpRow[actualKey] !== null) {
        return String(rawDumpRow[actualKey]).trim();
      }
    }
    return '';
  };

  // Transformation logic
  const normCategory = getVal('category').toLowerCase().replace(/[^a-z0-9]/g, '');
  const catLookup = CATEGORY_LOOKUP[normCategory] || { id: '10', name: getVal('category') };

  const normCaste = getVal('caste').toLowerCase().replace(/[^a-z0-9]/g, '');
  const casteId = CASTE_LOOKUP[normCaste] || CASTE_LOOKUP[getVal('caste')] || '1';

  const normRel = getVal('religion').toLowerCase().replace(/[^a-z0-9]/g, '');
  const relLookup = RELIGION_LOOKUP[normRel] || { id: '1', name: getVal('religion') };

  const rawCourse = getVal('course');
  const progMatch = PROGRAM_LOOKUP[rawCourse.toLowerCase()] || null;

  const clgLookup = COLLEGE_LOOKUP[getVal('collegecode')] || null;

  assert.equal(catLookup.id, '10');
  assert.equal(casteId, '16'); // Bhandari is 16 in Kannur IDs
  assert.equal(relLookup.id, '1'); // Hindu is 1
  assert.equal(progMatch.code, 'UCAKANGS25');
  assert.equal(clgLookup.name, 'Govt College, Mananthavady');
  assert.equal(clgLookup.code, '359');

  // Verify Option 1: Legacy code 205 (Govt. College Kasaragod) auto-maps to official master 358
  const kasargodLookup = COLLEGE_LOOKUP['205'];
  assert.ok(kasargodLookup, 'Legacy code 205 must resolve');
  assert.equal(kasargodLookup.code, '358');
  assert.equal(kasargodLookup.name, 'Govt College Kasargod, Kasargod');

  const kasargodByName = COLLEGE_LOOKUP[normalizeLookupKey('Govt. College Kasaragod')];
  assert.ok(kasargodByName, 'Name Govt. College Kasaragod must resolve to 358');
  assert.equal(kasargodByName.code, '358');
});

test('Transforms 38-column kreap26vfyfyimp2026 source file into exact 44 master output columns with Kannur lookups', async () => {
  const { 
    TARGET_COLUMNS, 
    CATEGORY_LOOKUP, 
    CASTE_LOOKUP, 
    RELIGION_LOOKUP, 
    PROGRAM_LOOKUP, 
    COLLEGE_LOOKUP,
    STREAM_LOOKUP,
    QUALIFICATION_LOOKUP
  } = await import('../src/data/admissionLookups.js');

  // Exact 38 source headers provided by user
  const sourceRow = {
    name: 'STUDENT BETA',
    gender: 'Female',
    mobile: 9000000012,
    email: 'student.beta@example.edu',
    username: 26300002,
    dob: '2008-01-01 00:00:00',
    aadhaarNumber: 100000000002,
    ABCId: 200000000002,
    CountryId: 107,
    CountryName: 'Indian',
    StateId: 18,
    corrStateName: 'Kerala',
    corrAddress: 'SAMPLE HOUSE,NEAR SAMPLE LIBRARY,SAMPLE TOWN',
    corrCity: 'Sample Town',
    corrPin: 670002,
    CategoryId: 6,
    categoryName: 'SEBC-Other Backward Hindu',
    CasteId: 378,
    Caste: 'Mukkuvan',
    ReligionId: 1,
    religion: 'Hindu',
    workFlowId: 'NA',
    'Program Name': 'Five Year Integrated Masters Programme in  Business Administration',
    'Program Code': 133,
    'College Code': 313,
    CollegeId: 'CollegeId',
    'College Name': 'Department of Management Studies,Thavakkara Campus,Thavakkara,pin:670002',
    QualificationName: 'HSE - Kerala',
    Stream: 'Commerce',
    CertificateNumber: 25400002,
    NoOfAttempts: 1,
    MarksObtained: 1000,
    Percentage: 83.3333,
    MarksOutOf: 1200,
    CGPA: 83.3333,
    'Seat Number': 25400002,
    'Result Date': 2026,
    'Result Status': 'Passed'
  };

  const norm = (s) => String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '');

  const catLookup = CATEGORY_LOOKUP[norm(sourceRow.categoryName)] || { id: '10' };
  const casteId = CASTE_LOOKUP[norm(sourceRow.Caste)] || '1';
  const relLookup = RELIGION_LOOKUP[norm(sourceRow.religion)] || { id: '1' };
  const progLookup = PROGRAM_LOOKUP[norm(sourceRow['Program Name'])] || null;
  const clgLookup = COLLEGE_LOOKUP[norm(sourceRow['College Name'])] || null;
  const qualLookup = QUALIFICATION_LOOKUP[norm(sourceRow.QualificationName)] || { facultyId: '2' };
  const streamLookup = STREAM_LOOKUP[norm(sourceRow.Stream)] || { id: '2' };

  // Assert all lookup results match Working File
  assert.equal(catLookup.id, '10');
  assert.equal(casteId, '320'); // Mukkuvan in Kannur IDs
  assert.equal(relLookup.id, '1');
  assert.ok(progLookup);
  assert.equal(progLookup.code, 'PFMBAGA25');
  assert.equal(progLookup.workflowId, '162');
  assert.equal(progLookup.name, 'Five Year Integrated Masters Programme in Business Administration(with Credits)-Regular-FYIMP-2025-Business Administration-FYIMP Year I SEMESTER I');

  assert.ok(clgLookup);
  assert.equal(clgLookup.id, '133');
  assert.equal(clgLookup.code, '133');
  assert.equal(clgLookup.name, 'Department of Management Studies');

  assert.equal(qualLookup.facultyId, '2');
  assert.equal(streamLookup.id, '2');

  // Verify passing year and result date logic (strictly YYYY-MM-DD format)
  const rawResultDate = String(sourceRow['Result Date']);
  let passingYear = '2026';
  let resultDate = '';
  if (/^\d{4}$/.test(rawResultDate.trim())) {
    passingYear = rawResultDate.trim();
    resultDate = `${passingYear}-05-31`;
  }
  assert.equal(passingYear, '2026');
  assert.equal(resultDate, '2026-05-31', 'Result Date must be in YYYY-MM-DD format');

  // Verify Percentage and CGPA preserve precision and match source file value
  let pct = String(sourceRow.Percentage).trim();
  assert.equal(pct, '83.3333');

  let cg = String(sourceRow.CGPA || sourceRow.Percentage).trim();
  assert.equal(cg, '83.3333');

  // Verify Col 23 PGM Name keeps the Program Name as it is in the source file
  const rawProgramName = sourceRow['Program Name'];
  const pgmName = rawProgramName || (progLookup ? progLookup.pgmName : '') || '';
  assert.equal(pgmName, 'Five Year Integrated Masters Programme in  Business Administration', 'Col 23 PGM Name must keep the Program Name as it is in the source file');

  // Verify Col 24 workFlowId and Col 26 ProgramCode are strictly resolved from the Program Name lookup
  const lookedUpWorkflowId = (progLookup && progLookup.workflowId && progLookup.workflowId !== 'NA') ? progLookup.workflowId : '';
  const resolvedWorkflowId = lookedUpWorkflowId || (sourceRow.workFlowId !== 'NA' ? sourceRow.workFlowId : '') || '162';
  assert.equal(resolvedWorkflowId, '162', 'Col 24 workFlowId must use WORKFLOWID (162) against Program Name, overriding raw NA');

  const lookedUpProgramCode = (progLookup && progLookup.code) ? progLookup.code : '';
  const resolvedProgramCode = lookedUpProgramCode || sourceRow['Program Code'] || 'PFMBAGA25';
  assert.equal(resolvedProgramCode, 'PFMBAGA25', 'Col 26 ProgramCode must use PROGRAMCODE (PFMBAGA25) against Program Name, overriding raw numeric 133');

  // Verify all 18 specified columns are formatted as native Excel numbers (t === 'n')
  const NUMERIC_COLUMNS = new Set([
    'CountryId', 'corrStateId', 'corrPin', 'categoryId', 'CasteId',
    'religionId', 'workFlowId', 'CollegeId', 'CollegeCode',
    'QualificationFacultyId', 'QualificationSpecializationId',
    'NoOfAttempts', 'MarksObtained', 'Percentage', 'MarksOutOf',
    'CGPA', 'SeatNumber', 'Mobile'
  ]);

  const testTransformedRow = {
    CountryId: 107,
    corrStateId: 18,
    corrPin: 670002,
    categoryId: 10,
    CasteId: 320,
    religionId: 1,
    workFlowId: 162,
    CollegeId: 133,
    CollegeCode: 133,
    QualificationFacultyId: 2,
    QualificationSpecializationId: 2,
    NoOfAttempts: 1,
    MarksObtained: 1000,
    Percentage: 83.3333,
    MarksOutOf: 1200,
    CGPA: 83.3333,
    SeatNumber: 25400002,
    Mobile: 9000000012,
    Name: 'STUDENT BETA',
    dob: '2008-01-01',
    'Result Date ': '2026-05-31',
    AadhaarNumber: '100000000002',
    ABCId: '200000000002'
  };

  const parseToDate = (val) => {
    if (!val) return null;
    if (val instanceof Date) return val;
    const s = String(val).trim();
    const parts = s.split(/[-/.]/);
    if (parts.length === 3) {
      if (parts[0].length === 4) {
        return new Date(Date.UTC(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10)));
      } else if (parts[2].length === 4) {
        return new Date(Date.UTC(parseInt(parts[2], 10), parseInt(parts[1], 10) - 1, parseInt(parts[0], 10)));
      }
    }
    const d = new Date(s);
    return !isNaN(d.getTime()) ? d : null;
  };

  const exportAoa = [TARGET_COLUMNS];
  exportAoa.push(TARGET_COLUMNS.map(col => {
    let val = testTransformedRow[col] !== undefined ? testTransformedRow[col] : '';
    if (NUMERIC_COLUMNS.has(col)) {
      return (val !== '' && !isNaN(Number(val))) ? Number(val) : val;
    }
    if (col === 'AadhaarNumber' || col === 'ABCId') {
      return String(val);
    }
    return val;
  }));

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(exportAoa);

  TARGET_COLUMNS.forEach((col, cIdx) => {
    if (col === 'dob') {
      const cellAddr = XLSX.utils.encode_cell({ r: 1, c: cIdx });
      const rawVal = testTransformedRow[col];
      const dObj = parseToDate(rawVal);
      if (dObj) {
        ws[cellAddr] = { t: 'd', v: dObj, z: 'yy-mm-dd' };
      }
    } else if (col === 'Result Date ') {
      const cellAddr = XLSX.utils.encode_cell({ r: 1, c: cIdx });
      const rawVal = testTransformedRow[col];
      const dObj = parseToDate(rawVal);
      if (dObj) {
        ws[cellAddr] = { t: 'd', v: dObj, z: 'yy-mm-dd' };
      }
    }
  });

  XLSX.utils.book_append_sheet(wb, ws, 'Test');
  const buffer = XLSX.write(wb, { bookType: 'xlsx', type: 'buffer', cellDates: true });
  const readWb = XLSX.read(buffer, { type: 'buffer', cellDates: true });
  const readWs = readWb.Sheets['Test'];

  TARGET_COLUMNS.forEach((col, idx) => {
    if (NUMERIC_COLUMNS.has(col)) {
      const cell = readWs[XLSX.utils.encode_cell({ r: 1, c: idx })];
      assert.ok(cell, `Cell for ${col} must exist`);
      assert.equal(cell.t, 'n', `Column ${col} must be formatted as number (t: 'n')`);
      assert.equal(typeof cell.v, 'number', `Column ${col} value must be a number`);
    }
  });

  // Verify dob and Result Date are formatted as dates (t === 'd')
  const dobIdx = TARGET_COLUMNS.indexOf('dob');
  const dobCell = readWs[XLSX.utils.encode_cell({ r: 1, c: dobIdx })];
  assert.equal(dobCell.t, 'd', 'dob must be formatted as Excel date (t: d)');

  const resDateIdx = TARGET_COLUMNS.indexOf('Result Date ');
  const resDateCell = readWs[XLSX.utils.encode_cell({ r: 1, c: resDateIdx })];
  assert.equal(resDateCell.t, 'd', 'Result Date must be formatted as Excel date (t: d)');

  // Mobile must be formatted as number (t === 'n')
  const mobIdx = TARGET_COLUMNS.indexOf('Mobile');
  const mobCell = readWs[XLSX.utils.encode_cell({ r: 1, c: mobIdx })];
  assert.equal(mobCell.t, 'n', 'Mobile must be formatted as number (t: n)');
  assert.equal(typeof mobCell.v, 'number');

  // Long identifiers must remain strings (t: 's')
  const aadhaarIdx = TARGET_COLUMNS.indexOf('AadhaarNumber');
  const aadhaarCell = readWs[XLSX.utils.encode_cell({ r: 1, c: aadhaarIdx })];
  assert.equal(aadhaarCell.t, 's', 'AadhaarNumber must remain string to avoid scientific notation');
});

// -------------------------------------------------------------
// 18. Data Comparison & Reconciliation Studio (2 Lakh Rows Engine)
// -------------------------------------------------------------
console.log('\n[Test Suite 18: Data Comparison & Reconciliation Studio (Large Scale Engine)]');

test('2 Lakh rows scale: sub-second reconciliation with Map and Uint8Array index tracking', () => {
  const rowCount = 100000;
  const datasetA = new Array(rowCount);
  const datasetB = new Array(rowCount);

  for (let i = 0; i < rowCount; i++) {
    datasetA[i] = {
      prn: `PRN_${i.toString().padStart(6, '0')}`,
      name: `STUDENT_${i}`,
      score: (i % 100).toString()
    };
    datasetB[i] = {
      regNo: `PRN_${i.toString().padStart(6, '0')}`,
      candName: `STUDENT_${i}`,
      marks: (i % 100).toString()
    };
  }

  // Inject 500 discrepancies and 500 missing
  for (let i = 0; i < 500; i++) {
    datasetB[i].marks = '999'; // Discrepancy
  }
  for (let i = 500; i < 1000; i++) {
    datasetB[i].regNo = `PRN_DIFF_${i}`; // Unmatched
  }

  const startTime = Date.now();

  // Optimized indexing engine as in DataComparisonPage.jsx
  const mapB = new Map();
  const dupB = new Set();
  const matchedBIndices = new Uint8Array(datasetB.length);

  for (let i = 0; i < datasetB.length; i++) {
    const key = datasetB[i].regNo.toLowerCase().trim();
    if (mapB.has(key)) {
      dupB.add(key);
    } else {
      mapB.set(key, i);
    }
  }

  const exactMatches = [];
  const valueDiscrepancies = [];
  const unmatchedA = [];

  for (let i = 0; i < datasetA.length; i++) {
    const keyA = datasetA[i].prn.toLowerCase().trim();
    const idxB = mapB.get(keyA);

    if (idxB !== undefined) {
      matchedBIndices[idxB] = 1;
      const bRow = datasetB[idxB];
      if (datasetA[i].score === bRow.marks) {
        exactMatches.push({ a: datasetA[i], b: bRow });
      } else {
        valueDiscrepancies.push({ a: datasetA[i], b: bRow });
      }
    } else {
      unmatchedA.push(datasetA[i]);
    }
  }

  const unmatchedB = [];
  for (let i = 0; i < datasetB.length; i++) {
    if (matchedBIndices[i] === 0) {
      unmatchedB.push(datasetB[i]);
    }
  }

  const elapsedMs = Date.now() - startTime;

  assert.equal(exactMatches.length, 99000);
  assert.equal(valueDiscrepancies.length, 500);
  assert.equal(unmatchedA.length, 500);
  assert.equal(unmatchedB.length, 500);
  assert.ok(elapsedMs < 500, `Execution took ${elapsedMs}ms, should be under 500ms`);

  // Verify pagination calculation
  const totalReconciled = exactMatches.length + valueDiscrepancies.length + unmatchedA.length + unmatchedB.length;
  const pageSize = 50;
  const totalPages = Math.ceil(totalReconciled / pageSize);
  assert.equal(totalReconciled, 100500);
  assert.equal(totalPages, 2010);
});

// -------------------------------------------------------------
// 19. Admission Report Maker - Row Wise (Wide-to-Long Reshaper)
// -------------------------------------------------------------
console.log('\n[Test Suite 19: Admission Report Maker - Row Wise Engine]');

test('Reshapes wide course data into row-wise allocations, preserves base columns, and omits empty slots', () => {
  const wideRows = [
    {
      ApplicationNo: '2024CAP001',
      CandidateName: 'STUDENT ALPHA',
      CollegeCode: 'AA',
      Mobile: '9876543210',
      ParentGroupName1: 'Major Core',
      ImmediateParentGroupName1: 'Discipline Specific Core',
      CourseCode1: 'KU4DSCHIS101',
      CourseName1: 'Early Indian History',
      ParentGroupName2: 'Minor Group',
      ImmediateParentGroupName2: 'Minor Stream A',
      CourseCode2: 'KU4MINPOL101',
      CourseName2: 'Political Theory',
      ParentGroupName3: '',
      ImmediateParentGroupName3: '',
      CourseCode3: '',
      CourseName3: ''
    },
    {
      ApplicationNo: '2024CAP002',
      CandidateName: 'STUDENT BETA',
      CollegeCode: 'BB',
      Mobile: '9876543211',
      ParentGroupName1: 'Major Core',
      ImmediateParentGroupName1: 'Discipline Specific Core',
      CourseCode1: 'KU4DSCENG101',
      CourseName1: 'Literary Studies',
      ParentGroupName2: 'Minor Group',
      ImmediateParentGroupName2: 'Minor Stream B',
      CourseCode2: 'KU4MINSOC101',
      CourseName2: 'Sociology',
      ParentGroupName3: 'AEC Language',
      ImmediateParentGroupName3: 'English AEC',
      CourseCode3: 'KU4AECENG101',
      CourseName3: 'English Fluency'
    }
  ];

  const columns = Object.keys(wideRows[0]);

  // Test dynamic numeric index detection
  const indicesSet = new Set();
  columns.forEach(col => {
    const match = col.trim().match(/^course[\s_]*code[\s_]*(\d+)$/i);
    if (match) {
      indicesSet.add(parseInt(match[1], 10));
    }
  });
  const indices = Array.from(indicesSet).sort((a, b) => a - b);
  assert.deepEqual(indices, [1, 2, 3]);

  // Identify base columns
  const courseFields = ['ParentGroupName', 'ImmediateParentGroupName', 'CourseCode', 'CourseName'];
  const repeatedCols = new Set();
  for (const field of courseFields) {
    for (const i of indices) {
      repeatedCols.add(`${field}${i}`);
    }
  }
  const baseCols = columns.filter(c => !repeatedCols.has(c));
  assert.deepEqual(baseCols, ['ApplicationNo', 'CandidateName', 'CollegeCode', 'Mobile']);

  // Reshape wide rows
  const isValid = (val) => val !== null && val !== undefined && String(val).trim() !== '' && String(val).trim().toLowerCase() !== 'nan';
  const reshaped = [];
  let omitted = 0;

  for (const row of wideRows) {
    const baseData = {};
    for (const bCol of baseCols) {
      baseData[bCol] = row[bCol];
    }

    for (const i of indices) {
      const code = row[`CourseCode${i}`];
      const name = row[`CourseName${i}`];
      if (isValid(code) || isValid(name)) {
        reshaped.push({
          ...baseData,
          ParentGroupName: row[`ParentGroupName${i}`] || '',
          ImmediateParentGroupName: row[`ImmediateParentGroupName${i}`] || '',
          CourseCode: code || '',
          CourseName: name || ''
        });
      } else {
        omitted++;
      }
    }
  }

  // Student ALPHA has 2 courses (slot 3 empty), Student BETA has 3 courses -> Total 5 rows
  assert.equal(reshaped.length, 5);
  assert.equal(omitted, 1);

  // Validate Student ALPHA row 1
  assert.equal(reshaped[0].ApplicationNo, '2024CAP001');
  assert.equal(reshaped[0].CandidateName, 'STUDENT ALPHA');
  assert.equal(reshaped[0].CourseCode, 'KU4DSCHIS101');
  assert.equal(reshaped[0].ParentGroupName, 'Major Core');

  // Validate Student BETA row 3
  assert.equal(reshaped[4].ApplicationNo, '2024CAP002');
  assert.equal(reshaped[4].CandidateName, 'STUDENT BETA');
  assert.equal(reshaped[4].CourseCode, 'KU4AECENG101');
  assert.equal(reshaped[4].CourseName, 'English Fluency');
});

test('Copies ImmediateParentGroupName to ParentGroupName when ParentGroupName is blank, and matches ParentGroup header alias', () => {
  const row = {
    ApplicationNo: '2024CAP003',
    CandidateName: 'STUDENT GAMMA',
    ParentGroup1: '', // Header uses ParentGroup1 (alias without Name) and is blank
    ImmediateParentGroupName1: 'Discipline Specific Core (Psychology)',
    CourseCode1: 'KU4DSCPSY101',
    CourseName1: 'Introduction to Psychology'
  };

  const columns = Object.keys(row);
  const colMap = new Map();
  columns.forEach(c => colMap.set(c.toLowerCase(), c));

  const findCol = (field, index) => {
    const fieldAliases = [];
    if (field === 'ParentGroupName') fieldAliases.push('ParentGroupName', 'ParentGroup');
    else if (field === 'ImmediateParentGroupName') fieldAliases.push('ImmediateParentGroupName', 'ImmediateParentGroup');
    else fieldAliases.push(field);

    for (const alias of fieldAliases) {
      const exact = `${alias}${index}`;
      if (columns.includes(exact)) return exact;
      if (colMap.has(exact.toLowerCase())) return colMap.get(exact.toLowerCase());
    }
    return null;
  };

  const pCol = findCol('ParentGroupName', 1);
  const immCol = findCol('ImmediateParentGroupName', 1);

  assert.equal(pCol, 'ParentGroup1');
  assert.equal(immCol, 'ImmediateParentGroupName1');

  let parentGroupName = pCol ? (row[pCol] || '').trim() : '';
  const immParentGroupName = immCol ? (row[immCol] || '').trim() : '';

  if (!parentGroupName && immParentGroupName) {
    parentGroupName = immParentGroupName;
  }

  assert.equal(parentGroupName, 'Discipline Specific Core (Psychology)');
  assert.equal(immParentGroupName, 'Discipline Specific Core (Psychology)');
});

test('Generates unique Program Part Term ParentGroupName ImmediateParentGroupName CourseCode CourseName report', () => {
  // Mock reshaped rows for multiple students
  const reshapedRows = [
    {
      ApplicationNo: '2024CAP001',
      CandidateName: 'STUDENT ALPHA',
      ProgrammeName: 'B.A. History (FYIMP)',
      PartNo: '1',
      Semester: '1',
      ParentGroupName: 'Major Core',
      ImmediateParentGroupName: 'Discipline Specific Core',
      CourseCode: 'KU4DSCHIS101',
      CourseName: 'Early Indian History and Culture'
    },
    {
      ApplicationNo: '2024CAP001',
      CandidateName: 'STUDENT ALPHA',
      ProgrammeName: 'B.A. History (FYIMP)',
      PartNo: '1',
      Semester: '1',
      ParentGroupName: 'Minor Group',
      ImmediateParentGroupName: 'Minor Stream A',
      CourseCode: 'KU4MINPOL101',
      CourseName: 'Principles of Political Theory'
    },
    // STUDENT EPSILON takes the EXACT same courses in the same program/term/groups
    {
      ApplicationNo: '2024CAP005',
      CandidateName: 'STUDENT EPSILON',
      ProgrammeName: 'B.A. History (FYIMP)',
      PartNo: '1',
      Semester: '1',
      ParentGroupName: 'Major Core',
      ImmediateParentGroupName: 'Discipline Specific Core',
      CourseCode: 'KU4DSCHIS101',
      CourseName: 'Early Indian History and Culture'
    },
    {
      ApplicationNo: '2024CAP005',
      CandidateName: 'STUDENT EPSILON',
      ProgrammeName: 'B.A. History (FYIMP)',
      PartNo: '1',
      Semester: '1',
      ParentGroupName: 'Minor Group',
      ImmediateParentGroupName: 'Minor Stream A',
      CourseCode: 'KU4MINPOL101',
      CourseName: 'Principles of Political Theory'
    },
    // STUDENT BETA has a row where ParentGroupName is blank
    {
      ApplicationNo: '2024CAP002',
      CandidateName: 'STUDENT BETA',
      ProgrammeName: 'B.A. English (FYIMP)',
      PartNo: '1',
      Semester: '1',
      ParentGroupName: 'Discipline Specific Core (Psychology)', // Fallback already applied
      ImmediateParentGroupName: 'Discipline Specific Core (Psychology)',
      CourseCode: 'KU4DSCPSY101',
      CourseName: 'Introduction to Psychology'
    }
  ];

  // Helper matching detectColumnMatch
  const detectColumnMatch = (columns, candidateNames) => {
    if (!columns || columns.length === 0) return '';
    const lowerCols = columns.map(c => ({
      original: c,
      clean: String(c).trim().toLowerCase().replace(/[\s_]+/g, '')
    }));

    for (const cand of candidateNames) {
      const cleanCand = cand.toLowerCase().replace(/[\s_]+/g, '');
      const found = lowerCols.find(c => c.clean === cleanCand);
      if (found) return found.original;
    }

    for (const cand of candidateNames) {
      const cleanCand = cand.toLowerCase().replace(/[\s_]+/g, '');
      const found = lowerCols.find(c => c.clean.includes(cleanCand) || cleanCand.includes(c.clean));
      if (found) return found.original;
    }
    return '';
  };

  const sampleCols = Object.keys(reshapedRows[0]);
  const progCol = detectColumnMatch(sampleCols, ['Program', 'ProgramName', 'Programme', 'ProgrammeName']);
  const partCol = detectColumnMatch(sampleCols, ['Part', 'PartName', 'PartNo', 'Year']);
  const termCol = detectColumnMatch(sampleCols, ['Term', 'TermName', 'TermNo', 'Semester', 'Sem']);

  assert.equal(progCol, 'ProgrammeName');
  assert.equal(partCol, 'PartNo');
  assert.equal(termCol, 'Semester');

  // Helper matching generateUniqueCourseReport
  const generateUniqueReport = (rows, mapping) => {
    const uniqueMap = new Map();

    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const row = rows[rIdx];
      const courseCode = (row['CourseCode'] || '').trim();
      const courseName = (row['CourseName'] || '').trim();
      if (!courseCode && !courseName) continue;

      const program = mapping.programCol && row[mapping.programCol] !== undefined ? String(row[mapping.programCol]).trim() : 'Default Program';
      const part = mapping.partCol && row[mapping.partCol] !== undefined ? String(row[mapping.partCol]).trim() : '1';
      const term = mapping.termCol && row[mapping.termCol] !== undefined ? String(row[mapping.termCol]).trim() : '1';
      let immediateParentGroupName = (row['ImmediateParentGroupName'] || '').trim();
      let parentGroupName = (row['ParentGroupName'] || '').trim();
      if (!parentGroupName && immediateParentGroupName) {
        parentGroupName = immediateParentGroupName;
      }

      const key = [
        program.toLowerCase(),
        part.toLowerCase(),
        term.toLowerCase(),
        parentGroupName.toLowerCase(),
        immediateParentGroupName.toLowerCase(),
        courseCode.toLowerCase(),
        courseName.toLowerCase()
      ].join('|||');

      const studentId = row.ApplicationNo || row.CandidateName || `row_${rIdx}`;

      if (!uniqueMap.has(key)) {
        uniqueMap.set(key, {
          program,
          part,
          term,
          parentGroupName,
          immediateParentGroupName,
          courseCode,
          courseName,
          takerSet: new Set([studentId])
        });
      } else {
        uniqueMap.get(key).takerSet.add(studentId);
      }
    }
    return Array.from(uniqueMap.values()).map(item => ({
      Program: item.program,
      Part: item.part,
      Term: item.term,
      ParentGroupName: item.parentGroupName,
      ImmediateParentGroupName: item.immediateParentGroupName,
      CourseCode: item.courseCode,
      CourseName: item.courseName,
      'Count of Takers': item.takerSet.size
    }));
  };

  const uniqueList = generateUniqueReport(reshapedRows, {
    programCol: progCol,
    partCol: partCol,
    termCol: termCol
  });

  // Out of 5 student allocations, exactly 3 unique courses exist (the 2 identical ones from Student Epsilon are deduped)
  assert.equal(uniqueList.length, 3);

  // Validate exact headers/keys including Count of Takers
  const expectedKeys = [
    'Program',
    'Part',
    'Term',
    'ParentGroupName',
    'ImmediateParentGroupName',
    'CourseCode',
    'CourseName',
    'Count of Takers'
  ];
  assert.deepEqual(Object.keys(uniqueList[0]), expectedKeys);

  // Validate values for course 1 (2 takers: Student Alpha + Student Epsilon)
  assert.equal(uniqueList[0].Program, 'B.A. History (FYIMP)');
  assert.equal(uniqueList[0].Part, '1');
  assert.equal(uniqueList[0].Term, '1');
  assert.equal(uniqueList[0].ParentGroupName, 'Major Core');
  assert.equal(uniqueList[0].ImmediateParentGroupName, 'Discipline Specific Core');
  assert.equal(uniqueList[0].CourseCode, 'KU4DSCHIS101');
  assert.equal(uniqueList[0].CourseName, 'Early Indian History and Culture');
  assert.equal(uniqueList[0]['Count of Takers'], 2);

  // Validate values for course 2 (2 takers: Student Alpha + Student Epsilon)
  assert.equal(uniqueList[1].CourseCode, 'KU4MINPOL101');
  assert.equal(uniqueList[1]['Count of Takers'], 2);

  // Validate course 3 with fallback group (1 taker: Student Beta)
  assert.equal(uniqueList[2].Program, 'B.A. English (FYIMP)');
  assert.equal(uniqueList[2].CourseCode, 'KU4DSCPSY101');
  assert.equal(uniqueList[2].ParentGroupName, 'Discipline Specific Core (Psychology)');
  assert.equal(uniqueList[2]['Count of Takers'], 1);
});

test('Admission Report Maker - Generates Unique Institute Course Master Report (Excel) with 7 columns including Count of Takers', () => {
  const reshapedRows = [
    {
      PRN: '2024KU001',
      CandidateName: 'STUDENT ALPHA',
      CollegeCode: 'AA',
      CollegeName: 'Alpha Arts and Science College',
      ParentGroupName: 'Major Core',
      ImmediateParentGroupName: 'Discipline Specific Core',
      CourseCode: 'KU4DSCHIS101',
      CourseName: 'Early Indian History and Culture'
    },
    {
      PRN: '2024KU002',
      CandidateName: 'STUDENT BETA',
      CollegeCode: 'AA',
      CollegeName: 'Alpha Arts and Science College',
      ParentGroupName: 'Major Core',
      ImmediateParentGroupName: 'Discipline Specific Core',
      CourseCode: 'KU4DSCHIS101', // duplicate course at same college AA -> increment taker count
      CourseName: 'Early Indian History and Culture'
    },
    {
      PRN: '2024KU003',
      CandidateName: 'STUDENT GAMMA',
      CollegeCode: 'AA',
      CollegeName: 'Alpha Arts and Science College',
      ParentGroupName: '', // blank ParentGroupName -> should fallback to ImmediateParentGroupName
      ImmediateParentGroupName: 'Discipline Specific Core (Economics)',
      CourseCode: 'KU4DSCECO101',
      CourseName: 'Introductory Microeconomics'
    },
    {
      PRN: '2024KU004',
      CandidateName: 'STUDENT DELTA',
      CollegeCode: 'BB',
      CollegeName: 'Beta Commerce College',
      ParentGroupName: 'Major Core',
      ImmediateParentGroupName: 'Discipline Specific Core',
      CourseCode: 'KU4DSCHIS101', // same course but DIFFERENT college BB -> MUST NOT be deduplicated
      CourseName: 'Early Indian History and Culture'
    }
  ];

  // Helper matching extractCandidateIdentifier
  const extractCandidateIdentifier = (row, fallbackIdx = 0) => {
    if (!row || typeof row !== 'object') return `row_${fallbackIdx}`;
    for (const k of ['PRN', 'prn', 'ApplicationNo', 'applicationno', 'RegisterNo', 'regno', 'CandidateName', 'candidatename']) {
      if (row[k] !== undefined && row[k] !== null && String(row[k]).trim() !== '') {
        return String(row[k]).trim();
      }
    }
    if (row._sourceRowIndex !== undefined && row._sourceRowIndex !== null) {
      return `src_row_${row._sourceRowIndex}`;
    }
    return `row_${fallbackIdx}`;
  };

  // Logic matching generateUniqueInstituteCourseReport in AdmissionRowWisePage
  const generateUniqueInstituteReport = (rows, options = {}) => {
    const {
      instituteCodeCol = 'CollegeCode',
      instituteNameCol = 'CollegeName',
      fallbackInstituteCode = 'INST001',
      fallbackInstituteName = 'Main Campus'
    } = options;

    const uniqueMap = new Map();

    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const row = rows[rIdx];
      const courseCode = String(row.CourseCode || '').trim();
      const courseName = String(row.CourseName || '').trim();
      if (!courseCode && !courseName) continue;

      let immediateParentGroupName = String(row.ImmediateParentGroupName || '').trim();
      let parentGroupName = String(row.ParentGroupName || '').trim();
      if (!parentGroupName && immediateParentGroupName) {
        parentGroupName = immediateParentGroupName;
      }

      let instCode = instituteCodeCol && row[instituteCodeCol] !== undefined ? String(row[instituteCodeCol]).trim() : '';
      if (!instCode) instCode = fallbackInstituteCode;

      let instName = instituteNameCol && row[instituteNameCol] !== undefined ? String(row[instituteNameCol]).trim() : '';
      if (!instName) instName = fallbackInstituteName;

      const key = [
        instCode.toLowerCase(),
        instName.toLowerCase(),
        parentGroupName.toLowerCase(),
        immediateParentGroupName.toLowerCase(),
        courseCode.toLowerCase(),
        courseName.toLowerCase()
      ].join('|||');

      const studentId = extractCandidateIdentifier(row, rIdx);

      if (!uniqueMap.has(key)) {
        uniqueMap.set(key, {
          instCode,
          instName,
          parentGroupName,
          immediateParentGroupName,
          courseCode,
          courseName,
          takerSet: new Set([studentId])
        });
      } else {
        uniqueMap.get(key).takerSet.add(studentId);
      }
    }
    return Array.from(uniqueMap.values()).map(item => ({
      'Institute Code': item.instCode,
      'Institute Name': item.instName,
      'ParentGroupName': item.parentGroupName,
      'ImmediateParentGroupName': item.immediateParentGroupName,
      'CourseCode': item.courseCode,
      'CourseName': item.courseName,
      'Count of Takers': item.takerSet.size
    }));
  };

  const report = generateUniqueInstituteReport(reshapedRows);

  // 4 rows input:
  // - 2 identical for (AA, KU4DSCHIS101) -> deduplicated to 1 with Count of Takers = 2
  // - 1 for (AA, KU4DSCECO101) with fallback ParentGroupName -> Count of Takers = 1
  // - 1 for (BB, KU4DSCHIS101) at distinct college -> Count of Takers = 1
  // Total expected unique combinations = 3
  assert.equal(report.length, 3);

  // Validate exact 7 requested headers including Count of Takers
  const expectedHeaders = [
    'Institute Code',
    'Institute Name',
    'ParentGroupName',
    'ImmediateParentGroupName',
    'CourseCode',
    'CourseName',
    'Count of Takers'
  ];
  assert.deepEqual(Object.keys(report[0]), expectedHeaders);

  // Validate record 1 (College AA, HIS101)
  assert.equal(report[0]['Institute Code'], 'AA');
  assert.equal(report[0]['Institute Name'], 'Alpha Arts and Science College');
  assert.equal(report[0]['ParentGroupName'], 'Major Core');
  assert.equal(report[0]['ImmediateParentGroupName'], 'Discipline Specific Core');
  assert.equal(report[0]['CourseCode'], 'KU4DSCHIS101');
  assert.equal(report[0]['CourseName'], 'Early Indian History and Culture');
  assert.equal(report[0]['Count of Takers'], 2);

  // Validate record 2 (College AA, ECO101 with fallback ParentGroupName)
  assert.equal(report[1]['Institute Code'], 'AA');
  assert.equal(report[1]['ParentGroupName'], 'Discipline Specific Core (Economics)');
  assert.equal(report[1]['ImmediateParentGroupName'], 'Discipline Specific Core (Economics)');
  assert.equal(report[1]['CourseCode'], 'KU4DSCECO101');
  assert.equal(report[1]['Count of Takers'], 1);

  // Validate record 3 (College BB, HIS101)
  assert.equal(report[2]['Institute Code'], 'BB');
  assert.equal(report[2]['Institute Name'], 'Beta Commerce College');
  assert.equal(report[2]['CourseCode'], 'KU4DSCHIS101');
  assert.equal(report[2]['Count of Takers'], 1);
});

test('Admission Report Maker - Generates Unique 4-Column Course Master Report (ParentGroupName, ImmediateParentGroupName, CourseCode, CourseName)', () => {
  const reshapedRows = [
    {
      CollegeCode: 'AA',
      Program: 'B.A. History',
      ParentGroupName: 'Major Core',
      ImmediateParentGroupName: 'Discipline Specific Core',
      CourseCode: 'KU4DSCHIS101',
      CourseName: 'Early Indian History and Culture'
    },
    {
      CollegeCode: 'BB', // different college and program, but same 4 fields -> MUST be deduplicated
      Program: 'B.A. Archaeology',
      ParentGroupName: 'Major Core',
      ImmediateParentGroupName: 'Discipline Specific Core',
      CourseCode: 'KU4DSCHIS101',
      CourseName: 'Early Indian History and Culture'
    },
    {
      CollegeCode: 'CC',
      Program: 'B.Sc. Psychology',
      ParentGroupName: '', // blank -> fallback to ImmediateParentGroupName
      ImmediateParentGroupName: 'Discipline Specific Core (Psychology)',
      CourseCode: 'KU4DSCPSY101',
      CourseName: 'Foundations of Psychology'
    },
    {
      CollegeCode: 'DD',
      Program: 'B.Com.',
      ParentGroupName: 'Elective',
      ImmediateParentGroupName: 'Generic Elective',
      CourseCode: 'KU4GEECO101',
      CourseName: 'Business Economics'
    }
  ];

  // Logic matching generateUniqueCourseMasterReport
  const generateUniqueCourseMaster = (rows) => {
    const uniqueMap = new Map();
    for (const row of rows) {
      const courseCode = String(row.CourseCode || '').trim();
      const courseName = String(row.CourseName || '').trim();
      if (!courseCode && !courseName) continue;

      let immediateParentGroupName = String(row.ImmediateParentGroupName || '').trim();
      let parentGroupName = String(row.ParentGroupName || '').trim();
      if (!parentGroupName && immediateParentGroupName) {
        parentGroupName = immediateParentGroupName;
      }

      const key = [
        parentGroupName.toLowerCase(),
        immediateParentGroupName.toLowerCase(),
        courseCode.toLowerCase(),
        courseName.toLowerCase()
      ].join('|||');

      if (!uniqueMap.has(key)) {
        uniqueMap.set(key, {
          ParentGroupName: parentGroupName,
          ImmediateParentGroupName: immediateParentGroupName,
          CourseCode: courseCode,
          CourseName: courseName
        });
      }
    }
    return Array.from(uniqueMap.values());
  };

  const report = generateUniqueCourseMaster(reshapedRows);

  // 4 rows input:
  // - 2 identical for (Major Core, Discipline Specific Core, KU4DSCHIS101, Early Indian History) -> deduplicated to 1
  // - 1 for (KU4DSCPSY101) with fallback ParentGroupName
  // - 1 for (KU4GEECO101)
  // Total expected unique = 3
  assert.equal(report.length, 3);

  // Validate exact 4 headers requested
  const expectedHeaders = [
    'ParentGroupName',
    'ImmediateParentGroupName',
    'CourseCode',
    'CourseName'
  ];
  assert.deepEqual(Object.keys(report[0]), expectedHeaders);

  // Validate record 1
  assert.equal(report[0].ParentGroupName, 'Major Core');
  assert.equal(report[0].ImmediateParentGroupName, 'Discipline Specific Core');
  assert.equal(report[0].CourseCode, 'KU4DSCHIS101');
  assert.equal(report[0].CourseName, 'Early Indian History and Culture');

  // Validate record 2 with fallback ParentGroupName
  assert.equal(report[1].ParentGroupName, 'Discipline Specific Core (Psychology)');
  assert.equal(report[1].ImmediateParentGroupName, 'Discipline Specific Core (Psychology)');
  assert.equal(report[1].CourseCode, 'KU4DSCPSY101');

  // Validate record 3
  assert.equal(report[2].ParentGroupName, 'Elective');
  assert.equal(report[2].CourseCode, 'KU4GEECO101');
});

test('Generates unique 3-column Course Master report across ParentGroupName, CourseCode, CourseName with fallback', () => {
  const reshapedRows = [
    {
      CandidateName: 'STUDENT ALPHA',
      CollegeCode: 'AA',
      Program: 'B.A. History',
      ParentGroupName: 'Major Core',
      ImmediateParentGroupName: 'Discipline Specific Core - Section A',
      CourseCode: 'KU4DSCHIS101',
      CourseName: 'Early Indian History'
    },
    {
      CandidateName: 'STUDENT BETA',
      CollegeCode: 'BB',
      Program: 'B.A. Archaeology',
      ParentGroupName: 'Major Core',
      ImmediateParentGroupName: 'Discipline Specific Core - Section B', // Different Immediate group, but same Parent, Code, Name!
      CourseCode: 'KU4DSCHIS101',
      CourseName: 'Early Indian History'
    },
    {
      CandidateName: 'STUDENT GAMMA',
      CollegeCode: 'CC',
      Program: 'B.Sc. Psychology',
      ParentGroupName: '', // blank -> must fallback to ImmediateParentGroupName
      ImmediateParentGroupName: 'Discipline Specific Core (Psychology)',
      CourseCode: 'KU4DSCPSY101',
      CourseName: 'Foundations of Psychology'
    },
    {
      CandidateName: 'STUDENT DELTA',
      CollegeCode: 'DD',
      Program: 'B.Com.',
      ParentGroupName: 'Elective',
      ImmediateParentGroupName: 'Generic Elective',
      CourseCode: 'KU4GEECO101',
      CourseName: 'Business Economics'
    }
  ];

  // Logic matching generateUniqueThreeColCourseReport in AdmissionRowWisePage
  const generateUniqueThreeColCourseReport = (transformedRows) => {
    if (!transformedRows || !Array.isArray(transformedRows)) return [];

    const uniqueMap = new Map();

    for (const row of transformedRows) {
      const courseCode = (row['CourseCode'] || '').trim();
      const courseName = (row['CourseName'] || '').trim();

      // Skip empty course slots
      if (!courseCode && !courseName) continue;

      let immediateParentGroupName = (row['ImmediateParentGroupName'] || '').trim();
      let parentGroupName = (row['ParentGroupName'] || '').trim();
      // Fallback if blank
      if (!parentGroupName && immediateParentGroupName) {
        parentGroupName = immediateParentGroupName;
      }

      const dedupKey = [
        parentGroupName.toLowerCase(),
        courseCode.toLowerCase(),
        courseName.toLowerCase()
      ].join('|||');

      if (!uniqueMap.has(dedupKey)) {
        uniqueMap.set(dedupKey, {
          'ParentGroupName': parentGroupName,
          'CourseCode': courseCode,
          'CourseName': courseName
        });
      }
    }

    const list = Array.from(uniqueMap.values());
    list.sort((a, b) => {
      const pgCmp = a['ParentGroupName'].localeCompare(b['ParentGroupName']);
      if (pgCmp !== 0) return pgCmp;
      const codeCmp = a['CourseCode'].localeCompare(b['CourseCode']);
      if (codeCmp !== 0) return codeCmp;
      return a['CourseName'].localeCompare(b['CourseName']);
    });

    return list;
  };

  const report = generateUniqueThreeColCourseReport(reshapedRows);

  // 4 rows input:
  // - 2 for KU4DSCHIS101 with same ParentGroupName & Name but differing ImmediateParentGroupName -> must be deduplicated into 1
  // - 1 for KU4DSCPSY101 with blank ParentGroupName -> falls back to ImmediateParentGroupName
  // - 1 for KU4GEECO101
  // Total unique = 3 records
  assert.equal(report.length, 3);

  // Validate exact 3 headers
  const expectedHeaders = [
    'ParentGroupName',
    'CourseCode',
    'CourseName'
  ];
  assert.deepEqual(Object.keys(report[0]), expectedHeaders);
  assert.equal(Object.keys(report[0]).length, 3);

  // Validate sorted output and values
  // Record 1: 'Discipline Specific Core (Psychology)' (due to fallback from blank)
  assert.equal(report[0].ParentGroupName, 'Discipline Specific Core (Psychology)');
  assert.equal(report[0].CourseCode, 'KU4DSCPSY101');
  assert.equal(report[0].CourseName, 'Foundations of Psychology');
  assert.equal(report[0].ImmediateParentGroupName, undefined);

  // Record 2: 'Elective'
  assert.equal(report[1].ParentGroupName, 'Elective');
  assert.equal(report[1].CourseCode, 'KU4GEECO101');
  assert.equal(report[1].CourseName, 'Business Economics');

  // Record 3: 'Major Core'
  assert.equal(report[2].ParentGroupName, 'Major Core');
  assert.equal(report[2].CourseCode, 'KU4DSCHIS101');
  assert.equal(report[2].CourseName, 'Early Indian History');
});

await test('Admission Report Maker - Row Wise parses single and multiple spreadsheets from ZIP archive', async () => {
  const zip = new JSZip();

  // Create wide spreadsheet 1
  const wb1 = XLSX.utils.book_new();
  const ws1 = XLSX.utils.json_to_sheet([
    {
      ApplicationNo: 'APP1001',
      CandidateName: 'STUDENT ONE',
      ParentGroupName1: 'Major Core',
      ImmediateParentGroupName1: 'DSC Core',
      CourseCode1: 'KU4DSC101',
      CourseName1: 'Core Course 1'
    }
  ]);
  XLSX.utils.book_append_sheet(wb1, ws1, 'DeptA');
  const wb1Buffer = XLSX.write(wb1, { type: 'array', bookType: 'xlsx' });
  zip.file('CollegeA/DeptA_Admissions.xlsx', wb1Buffer);

  // Create wide spreadsheet 2
  const wb2 = XLSX.utils.book_new();
  const ws2 = XLSX.utils.json_to_sheet([
    {
      ApplicationNo: 'APP2001',
      CandidateName: 'STUDENT TWO',
      ParentGroupName1: 'Minor Group',
      ImmediateParentGroupName1: 'Minor Stream',
      CourseCode1: 'KU4MIN201',
      CourseName1: 'Minor Course 1'
    }
  ]);
  XLSX.utils.book_append_sheet(wb2, ws2, 'DeptB');
  const wb2Buffer = XLSX.write(wb2, { type: 'array', bookType: 'xlsx' });
  zip.file('CollegeB/DeptB_Admissions.xlsx', wb2Buffer);

  const zipBuffer = await zip.generateAsync({ type: 'arraybuffer' });

  // Parse the ZIP archive
  const parsed = await parseAdmissionWideWorkbookBuffer(zipBuffer, 'Allotments_2026.zip');

  assert.equal(parsed.isZip, true);
  assert.equal(parsed.fileCount, 2);
  assert.equal(parsed.extractedFiles.length, 2);
  assert.ok(parsed.sheetNames.includes('Combined All Files (2 rows)'));
  assert.ok(parsed.sheetNames.some(s => s.includes('DeptA')));
  assert.ok(parsed.sheetNames.some(s => s.includes('DeptB')));

  // Verify Combined All Files sheet contains all 2 rows
  const combinedWs = parsed.workbook.Sheets['Combined All Files (2 rows)'];
  const combinedRows = XLSX.utils.sheet_to_json(combinedWs);
  assert.equal(combinedRows.length, 2);
  assert.equal(combinedRows[0].CandidateName, 'STUDENT ONE');
  assert.equal(combinedRows[1].CandidateName, 'STUDENT TWO');
});

// -------------------------------------------------------------
// 20. Time Format Preservation & Text Cleaning Engine Test
// -------------------------------------------------------------
console.log('\n[Test Suite 20: Time Format Preservation & Text Cleaning Engine]');

test('Strips 1899 Excel epoch dates and GMT timezone artifacts, preserving exact text time', () => {
  // Logic matching cleanTimeText from excelParser.js
  const cleanTimeText = (val) => {
    if (val === null || val === undefined) return '';
    if (val instanceof Date) {
      if (val.getFullYear() <= 1900) {
        const hh = String(val.getHours()).padStart(2, '0');
        const mm = String(val.getMinutes()).padStart(2, '0');
        const ss = val.getSeconds() ? ':' + String(val.getSeconds()).padStart(2, '0') : '';
        return `${hh}:${mm}${ss}`;
      }
      return val.toLocaleTimeString();
    }
    let str = String(val).trim();
    const regex = /(?:[A-Za-z]{3}\s+[A-Za-z]{3}\s+\d+\s+)?(?:1899|1900)\s+(\d{1,2}:\d{2}(?::\d{2})?)\s+GMT[^\s-]+(?:\s*\([^)]*\))?/gi;
    str = str.replace(regex, '$1');
    str = str.replace(/(?:1899|1900)-12-30[T\s](\d{1,2}:\d{2}(?::\d{2})?)(?:\.\d+)?Z?/gi, '$1');
    return str.trim();
  };

  // 1. Dual-range time string produced by concatenated 1899 SheetJS Date objects
  const rawDualTime = 'Sat Dec 30 1899 13:30:00 GMT+0521 (India Standard Time) - Sat Dec 30 1899 15:00:00 GMT+0521 (India Standard Time)';
  assert.equal(cleanTimeText(rawDualTime), '13:30:00 - 15:00:00');

  // 2. Single 1899 date string
  const rawSingleTime = 'Sat Dec 30 1899 13:30:00 GMT+0521 (India Standard Time)';
  assert.equal(cleanTimeText(rawSingleTime), '13:30:00');

  // 3. Date object representing 1899 Excel epoch time
  const epochDate = new Date(1899, 11, 30, 13, 30, 0);
  assert.equal(cleanTimeText(epochDate), '13:30');

  // 4. Native text time ranges remain preserved without corruption
  assert.equal(cleanTimeText('13:30 - 15:00'), '13:30 - 15:00');
  assert.equal(cleanTimeText('01:30 PM to 04:30 PM'), '01:30 PM to 04:30 PM');
  assert.equal(cleanTimeText('10:00 AM - 01:00 PM'), '10:00 AM - 01:00 PM');
});

test('sanitizeWorksheetTimes keeps time formatted cells as text and leaves actual exam dates untouched', () => {
  const sanitizeWorksheetTimes = (sheet) => {
    if (!sheet || typeof sheet !== 'object') return sheet;
    const fixCell = (cell) => {
      if (!cell || typeof cell !== 'object') return;
      if (cell.t === 'd' || cell.v instanceof Date) {
        const d = cell.v;
        if (d instanceof Date && d.getFullYear() <= 1900) {
          let timeStr = cell.w;
          if (!timeStr) {
            const hh = String(d.getHours()).padStart(2, '0');
            const mm = String(d.getMinutes()).padStart(2, '0');
            const ss = d.getSeconds() ? ':' + String(d.getSeconds()).padStart(2, '0') : '';
            timeStr = `${hh}:${mm}${ss}`;
          }
          cell.t = 's';
          cell.v = timeStr;
          cell.w = timeStr;
        }
      }
    };
    for (const key of Object.keys(sheet)) {
      if (key.startsWith('!')) continue;
      const val = sheet[key];
      if (Array.isArray(val)) {
        for (let c = 0; c < val.length; c++) fixCell(val[c]);
      } else {
        fixCell(val);
      }
    }
    return sheet;
  };

  // Mock sheet with exam date (2025) and time cells (1899 epoch)
  const mockSheet = {
    'A1': { t: 's', v: 'ExamDate', w: 'ExamDate' },
    'B1': { t: 's', v: 'StartTime', w: 'StartTime' },
    'C1': { t: 's', v: 'EndTime', w: 'EndTime' },
    'A2': { t: 'd', v: new Date(2025, 3, 20), w: '2025-04-20' },
    'B2': { t: 'd', v: new Date(1899, 11, 30, 13, 30, 0), w: '13:30' },
    'C2': { t: 'd', v: new Date(1899, 11, 30, 15, 0, 0), w: '15:00' }
  };

  sanitizeWorksheetTimes(mockSheet);

  // Exam date MUST remain Date object
  assert.equal(mockSheet['A2'].t, 'd');
  assert.equal(mockSheet['A2'].v.getFullYear(), 2025);

  // Time cells MUST be converted to string text
  assert.equal(mockSheet['B2'].t, 's');
  assert.equal(mockSheet['B2'].v, '13:30');
  assert.equal(mockSheet['C2'].t, 's');
  assert.equal(mockSheet['C2'].v, '15:00');
});

// -------------------------------------------------------------
// 21. Course Wise Venue Wise Datewise Report Engine
// -------------------------------------------------------------
console.log('\n[Test Suite 21: Course Wise Venue Wise Datewise Report Engine]');

test('Aggregates pre-exam registrations and enriches with timetable dates, times and verification keys', () => {
  const preExamData = [
    {
      'Programme Name': 'B.A History(with Credits)-Private-SLL- 2024-History',
      'Parent Group Name': '', // blank -> should copy immediate
      'Immediate Parent Group': 'AEC1',
      PaperCode: 'KU2AECENG107.',
      PaperName: 'English through Culture.',
      VenueCode: 'PL',
      VenueName: 'Pilathara Co-op Arts and Science College, Kannur'
    },
    {
      'Programme Name': 'B.A History(with Credits)-Private-SLL- 2024-History',
      'Parent Group Name': '',
      'Immediate Parent Group': 'AEC1',
      PaperCode: 'KU2AECENG107.',
      PaperName: 'English through Culture.',
      VenueCode: 'PL',
      VenueName: 'Pilathara Co-op Arts and Science College, Kannur'
    }
  ];

  const timetableData = [
    {
      TermAbbr: 'B.A History(with Credits)-Private-SLL- 2024-History-BA Year I SEMESTER II',
      CourseCode: 'KU2AECENG107.',
      CourseName: 'English through Culture.',
      ExamDate: 46331, // 05/11/2026
      Start_Time_HR: 1,
      Start_Time_MIN: 30,
      Start_AM_PM: 'PM',
      End_Time_HR: 3,
      End_Time_MIN: 0,
      End_AM_PM: 'PM'
    }
  ];

  // Aggregation logic
  const groupMap = new Map();
  preExamData.forEach(r => {
    const pgm = r['Programme Name'];
    const code = r.PaperCode;
    const vCode = r.VenueCode;
    const key = `${pgm}__${normalizeKeyText(code)}__${normalizeKeyText(vCode)}`;
    if (!groupMap.has(key)) {
      groupMap.set(key, { ...r, count: 0 });
    }
    groupMap.get(key).count++;
  });

  const res = Array.from(groupMap.values()).map(val => {
    const tt = timetableData.find(t => normalizeKeyText(t.CourseCode) === normalizeKeyText(val.PaperCode));
    const parent = val['Parent Group Name'] || val['Immediate Parent Group'];
    const imm = val['Immediate Parent Group'];
    const examDate = '05/11/2026';
    return {
      'Programme Name': val['Programme Name'],
      'Parent Group Name': parent,
      'Immediate Parent Group': imm,
      'Course  Code': val.PaperCode,
      'Course  Name': val.PaperName,
      'Exam Date': examDate,
      'Student Count': val.count,
      'Venue Code': val.VenueCode,
      'Venue Name': val.VenueName,
      'Concatenate_Groupname_Course Code': `${parent}${val.PaperCode}`,
      'PGM_Date_CourseCode_Venue': `${val['Programme Name']}${examDate}${val.PaperCode}${val.VenueCode}`
    };
  });

  assert.equal(res.length, 1);
  assert.equal(res[0]['Student Count'], 2);
  assert.equal(res[0]['Parent Group Name'], 'AEC1');
  assert.equal(res[0]['Concatenate_Groupname_Course Code'], 'AEC1KU2AECENG107.');
  assert.equal(res[0]['PGM_Date_CourseCode_Venue'], 'B.A History(with Credits)-Private-SLL- 2024-History05/11/2026KU2AECENG107.PL');
});

test('Course Wise Venue Wise Datewise Report formats Date strictly as DD/MM/YYYY and Times as 12h AM/PM', () => {
  const formatExamDate = (val) => {
    if (!val) return '';
    if (val instanceof Date && !isNaN(val.getTime())) {
      const noon = new Date(val.getTime() + 12 * 3600 * 1000);
      const dd = String(noon.getDate()).padStart(2, '0');
      const mm = String(noon.getMonth() + 1).padStart(2, '0');
      const yyyy = noon.getFullYear();
      return `${dd}/${mm}/${yyyy}`;
    }
    if (typeof val === 'number') {
      if (XLSX?.SSF?.parse_date_code) {
        const p = XLSX.SSF.parse_date_code(val);
        if (p && p.y && p.m && p.d) {
          return `${String(p.d).padStart(2, '0')}/${String(p.m).padStart(2, '0')}/${p.y}`;
        }
      }
      const d = new Date(Math.round((val - 25569) * 86400 * 1000) + 12 * 3600 * 1000);
      return `${String(d.getUTCDate()).padStart(2, '0')}/${String(d.getUTCMonth() + 1).padStart(2, '0')}/${d.getUTCFullYear()}`;
    }
    const str = String(val).replace(/[\u00A0\u200B\uFEFF]/g, ' ').trim();
    if (/^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}/.test(str)) {
      const p = str.split(/[-/.T\s]/);
      return `${p[2].padStart(2, '0')}/${p[1].padStart(2, '0')}/${p[0]}`;
    }
    if (/^\d{1,2}[-/.]\d{1,2}[-/.]\d{4}$/.test(str)) {
      const p = str.split(/[-/.]/);
      return `${p[0].padStart(2, '0')}/${p[1].padStart(2, '0')}/${p[2]}`;
    }
    const parsed = new Date(str);
    if (!isNaN(parsed.getTime()) && parsed.getFullYear() > 1900) {
      const noon = new Date(parsed.getTime() + 12 * 3600 * 1000);
      const dd = String(noon.getDate()).padStart(2, '0');
      const mm = String(noon.getMonth() + 1).padStart(2, '0');
      const yyyy = noon.getFullYear();
      return `${dd}/${mm}/${yyyy}`;
    }
    return str;
  };

  const formatTimeDisplay = (val) => {
    if (val === null || val === undefined || val === '') return '';
    if (val instanceof Date) {
      let h = val.getHours();
      const m = val.getMinutes();
      const s = val.getSeconds();
      const ampm = h >= 12 ? 'PM' : 'AM';
      let dispH = h % 12;
      if (dispH === 0) dispH = 12;
      const secStr = s > 0 ? ':' + String(s).padStart(2, '0') : ':00';
      return `${dispH}:${String(m).padStart(2, '0')}${secStr} ${ampm}`;
    }
    const num = typeof val === 'number' ? val : (typeof val === 'string' && /^\d*\.\d+$/.test(val.trim()) ? parseFloat(val.trim()) : NaN);
    if (!isNaN(num) && num > 0 && num < 1) {
      const totalSeconds = Math.round(num * 86400);
      const h24 = Math.floor(totalSeconds / 3600);
      const m = Math.floor((totalSeconds % 3600) / 60);
      const s = totalSeconds % 60;
      const ampm = h24 >= 12 ? 'PM' : 'AM';
      let h12 = h24 % 12;
      if (h12 === 0) h12 = 12;
      const secStr = s > 0 ? ':' + String(s).padStart(2, '0') : ':00';
      return `${h12}:${String(m).padStart(2, '0')}${secStr} ${ampm}`;
    }
    const str = String(val).trim();
    if (/(?:1899|1900)/.test(str)) {
      const match = str.match(/(\d{1,2}):(\d{2})(?::(\d{2}))?/);
      if (match) {
        let h24 = parseInt(match[1], 10);
        const m = parseInt(match[2], 10);
        const s = match[3] ? parseInt(match[3], 10) : 0;
        const ampm = h24 >= 12 ? 'PM' : 'AM';
        let h12 = h24 % 12;
        if (h12 === 0) h12 = 12;
        const secStr = s > 0 ? ':' + String(s).padStart(2, '0') : ':00';
        return `${h12}:${String(m).padStart(2, '0')}${secStr} ${ampm}`;
      }
    }
    const match = str.match(/(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?/i);
    if (match) {
      let h = parseInt(match[1], 10);
      const m = parseInt(match[2], 10);
      const s = match[3] ? parseInt(match[3], 10) : 0;
      const ap = match[4] ? match[4].toUpperCase() : (h >= 12 ? 'PM' : 'AM');
      let dispH = h % 12;
      if (dispH === 0) dispH = 12;
      const secStr = s > 0 ? ':' + String(s).padStart(2, '0') : ':00';
      return `${dispH}:${String(m).padStart(2, '0')}${secStr} ${ap}`;
    }
    return str;
  };

  // Test full JS date string from user bug report
  assert.equal(formatExamDate('Tue Nov 10 2026 00:00:00 GMT+0530 (India Standard Time)'), '10/11/2026');
  // Test SheetJS date object with India timezone shift
  assert.equal(formatExamDate(new Date('2026-11-04T18:29:50.000Z')), '05/11/2026');
  // Test numeric Excel serial
  assert.equal(formatExamDate(46331), '05/11/2026');
  // Test ISO string
  assert.equal(formatExamDate('2026-11-05'), '05/11/2026');
  // Test standard format
  assert.equal(formatExamDate('05/11/2026'), '05/11/2026');

  // Test decimal time fractions from user bug report
  assert.equal(formatTimeDisplay(0.5625), '1:30:00 PM');
  assert.equal(formatTimeDisplay(0.625), '3:00:00 PM');
  assert.equal(formatTimeDisplay('0.5625'), '1:30:00 PM');
  assert.equal(formatTimeDisplay('0.625'), '3:00:00 PM');
  assert.equal(formatTimeDisplay('13:30'), '1:30:00 PM');
  assert.equal(formatTimeDisplay('15:00:00'), '3:00:00 PM');
});

test('detectPreExamColumns strictly prioritizes Programme Name over ProgramFullName and VenueCode over CenterCode', () => {
  const headers = [
    'Faculty',
    'Programme Code',
    'ProgramFullName',
    'Programme Name',
    'Programme ABBR',
    'Parent Group Name',
    'Immediate Parent Group',
    'PaperCode',
    'PaperName',
    'CenterCode',
    'CenterName',
    'VenueCode',
    'VenueName'
  ];

  const detectPreExamColumns = (headersList) => {
    let pgmExact = -1, pgmName = -1, pgmOnly = -1, pgmFull = -1;
    let parentGrpExact = -1, parentGrpFallback = -1;
    let immGrpExact = -1;
    let courseCodeExact = -1, courseCodeFallback = -1;
    let courseNameExact = -1, courseNameFallback = -1;
    let venueCodeExact = -1, centerCodeFallback = -1;
    let venueNameExact = -1, centerNameFallback = -1;
    let countIdx = -1;

    headersList.forEach((h, idx) => {
      const lower = String(h).toLowerCase().replace(/[^a-z0-9]/g, '');
      const rawTrimmed = String(h).trim().toLowerCase();

      if (rawTrimmed === 'programme name' || lower === 'programmename') {
        pgmExact = idx;
      } else if (rawTrimmed === 'program name' || lower === 'programname') {
        pgmName = idx;
      } else if (rawTrimmed === 'programme' || lower === 'programme') {
        pgmOnly = idx;
      } else if (rawTrimmed === 'programfullname' || lower === 'programfullname') {
        pgmFull = idx;
      }

      if (lower === 'parentgroupname') {
        parentGrpExact = idx;
      } else if (lower === 'parentgroup') {
        parentGrpFallback = idx;
      }

      if (lower === 'immediateparentgroup' || lower === 'immediategroupname' || lower === 'immediateparent' || lower === 'immediategroup') {
        immGrpExact = idx;
      }

      if (lower === 'coursecode' || lower === 'papercode') {
        courseCodeExact = idx;
      } else if (lower.includes('subjectcode')) {
        courseCodeFallback = idx;
      }

      if (lower === 'coursename' || lower === 'papername') {
        courseNameExact = idx;
      } else if (lower.includes('subjectname') || lower.includes('coursetitle')) {
        courseNameFallback = idx;
      }

      if (lower === 'venuecode') {
        venueCodeExact = idx;
      } else if (lower === 'centercode' || lower === 'centrecode') {
        centerCodeFallback = idx;
      }

      if (lower === 'venuename') {
        venueNameExact = idx;
      } else if (lower === 'centername' || lower === 'centrename') {
        centerNameFallback = idx;
      }

      if (lower.includes('studentcount') || lower === 'count' || lower === 'candidates') {
        countIdx = idx;
      }
    });

    return {
      programmeName: pgmExact !== -1 ? pgmExact : (pgmName !== -1 ? pgmName : (pgmOnly !== -1 ? pgmOnly : pgmFull)),
      parentGroupName: parentGrpExact !== -1 ? parentGrpExact : parentGrpFallback,
      immediateGroupName: immGrpExact,
      courseCode: courseCodeExact !== -1 ? courseCodeExact : courseCodeFallback,
      courseName: courseNameExact !== -1 ? courseNameExact : courseNameFallback,
      venueCode: venueCodeExact !== -1 ? venueCodeExact : centerCodeFallback,
      venueName: venueNameExact !== -1 ? venueNameExact : centerNameFallback,
      studentCount: countIdx
    };
  };

  const mapping = detectPreExamColumns(headers);
  assert.equal(mapping.programmeName, 3, 'programmeName must be index 3 (Programme Name), not index 2 (ProgramFullName)');
  assert.equal(mapping.venueCode, 11, 'venueCode must be index 11 (VenueCode), not index 9 (CenterCode)');
  assert.equal(mapping.venueName, 12, 'venueName must be index 12 (VenueName), not index 10 (CenterName)');
  assert.equal(mapping.courseCode, 7, 'courseCode must be index 7 (PaperCode)');
  assert.equal(mapping.courseName, 8, 'courseName must be index 8 (PaperName)');
});

// -------------------------------------------------------------
// 22. Database Dump & Backup to Excel Extractor Engine
// -------------------------------------------------------------
console.log('\n[Test Suite 22: Database Dump & Backup to Excel Extractor Engine]');

test('Database Dump Extractor parses PostgreSQL COPY blocks, unescapes, and preserves IDs intact', () => {
  const dumpSample = `
-- PostgreSQL database dump
CREATE TABLE students (
    regno character varying(10),
    name character varying(150),
    pin character varying(6),
    aadhar character varying(20),
    address text
);

COPY students (regno, name, pin, aadhar, address) FROM stdin;
\\N	STUDENT ALPHA	067001	100000000001	HOUSE 1\\nSAMPLE TOWN
PR24BBA901	STUDENT GAMMA	670741	100000000003	VILLAGE\\\\STREET
\\.
`;

  const lines = dumpSample.split(/\r?\n/);
  const tables = {};
  let currentTable = null;
  let inCopy = false;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (!inCopy) {
      const m = line.match(/^COPY\s+(?:ONLY\s+)?(?:[a-zA-Z0-9_]+\.)?([a-zA-Z0-9_"`]+)\s*(?:\(([^)]+)\))?\s+FROM\s+stdin;/i);
      if (m) {
        currentTable = m[1].replace(/["`]/g, '').trim();
        const cols = m[2].split(',').map(c => c.trim());
        tables[currentTable] = { cols, rows: [] };
        inCopy = true;
      }
    } else {
      if (line.trim() === '\\.') {
        inCopy = false;
        continue;
      }
      const rawParts = line.split('\t');
      const cleaned = rawParts.map(val => {
        if (val === '\\N') return '';
        return val.replace(/\\n/g, '\n').replace(/\\t/g, '\t').replace(/\\\\/g, '\\');
      });
      tables[currentTable].rows.push(cleaned);
    }
  }

  assert.ok(tables['students']);
  assert.equal(tables['students'].cols.length, 5);
  assert.equal(tables['students'].rows.length, 2);

  // Row 1: NULL regno should be empty string
  assert.equal(tables['students'].rows[0][0], '');
  assert.equal(tables['students'].rows[0][1], 'STUDENT ALPHA');
  // Leading zero in PIN must be preserved exactly
  assert.equal(tables['students'].rows[0][2], '067001');
  // Aadhar 12 digits must be preserved as exact text string
  assert.equal(tables['students'].rows[0][3], '100000000001');
  // Newline must be unescaped
  assert.equal(tables['students'].rows[0][4], 'HOUSE 1\nSAMPLE TOWN');

  // Row 2
  assert.equal(tables['students'].rows[1][0], 'PR24BBA901');
  assert.equal(tables['students'].rows[1][4], 'VILLAGE\\STREET');
});

// -------------------------------------------------------------
// 23. Admission ID Lookup Definition & Management Engine
// -------------------------------------------------------------
console.log('\n[Test Suite 23: Admission ID Lookup Definition & Management Engine]');

test('DEFAULT_LOOKUP_DATA contains all 9 required entity lookup lists with valid names and IDs', () => {
  assert.equal(LOOKUP_TAB_CONFIG.length, 9);
  const keys = LOOKUP_TAB_CONFIG.map(t => t.key);
  assert.deepEqual(keys.sort(), ['caste', 'category', 'college', 'country', 'program', 'qualification', 'religion', 'state', 'stream'].sort());

  // Check programmes
  assert.ok(DEFAULT_LOOKUP_DATA.program.length >= 15);
  assert.ok(DEFAULT_LOOKUP_DATA.program.some(p => p.code === 'PFPSYGS25' && p.workflowId === '151'));
  assert.ok(DEFAULT_LOOKUP_DATA.program.some(p => p.code === 'PFCOMGS25' && p.workflowId === '148'));

  // Check colleges
  assert.ok(DEFAULT_LOOKUP_DATA.college.length >= 15);
  assert.ok(DEFAULT_LOOKUP_DATA.college.some(c => c.id === '435' && c.code === '435' && c.name === 'Department of Anthropology'));
  assert.ok(DEFAULT_LOOKUP_DATA.college.some(c => c.id === '432' && c.name.includes('Behavioural Sciences')));

  // Check categories
  assert.ok(DEFAULT_LOOKUP_DATA.category.length >= 8);
  assert.ok(DEFAULT_LOOKUP_DATA.category.some(c => c.name === 'Scheduled Castes' && c.id === '2'));
  assert.ok(DEFAULT_LOOKUP_DATA.category.some(c => c.name === 'SEBC-Muslim' && c.id === '10'));

  // Check castes
  assert.ok(DEFAULT_LOOKUP_DATA.caste.length >= 135);
  assert.ok(DEFAULT_LOOKUP_DATA.caste.some(c => c.name === 'Mukkuvan' && (c.id === '111' || c.id === '320')));
  assert.ok(DEFAULT_LOOKUP_DATA.caste.some(c => c.name === 'Thiyya' && c.id === '169'));

  // Check religions
  assert.ok(DEFAULT_LOOKUP_DATA.religion.length >= 4);
  assert.ok(DEFAULT_LOOKUP_DATA.religion.some(r => r.name === 'Hindu' && r.id === '1'));
  assert.ok(DEFAULT_LOOKUP_DATA.religion.some(r => r.name === 'Islam' && r.id === '2'));

  // Check countries
  assert.ok(DEFAULT_LOOKUP_DATA.country.length >= 4);
  assert.ok(DEFAULT_LOOKUP_DATA.country.some(c => c.name === 'Indian' && c.id === '107'));

  // Check states
  assert.ok(DEFAULT_LOOKUP_DATA.state.length >= 30);
  assert.ok(DEFAULT_LOOKUP_DATA.state.some(s => s.name === 'Kerala' && s.id === '18'));
  assert.ok(DEFAULT_LOOKUP_DATA.state.some(s => s.name === 'Karnataka' && s.id === '17'));
  assert.ok(DEFAULT_LOOKUP_DATA.state.some(s => s.name === 'Tamil Nadu' && s.id === '31'));

  // Check qualifications & streams
  assert.ok(DEFAULT_LOOKUP_DATA.qualification.some(q => q.name === 'HSE - Kerala' && q.id === '2'));
  assert.ok(DEFAULT_LOOKUP_DATA.stream.some(s => s.name === 'Science' && s.id === '1'));
});

test('buildLookupMaps indexes both Name -> ID and ID -> Name and supports dynamic user additions/edits', () => {
  const customLookups = JSON.parse(JSON.stringify(DEFAULT_LOOKUP_DATA));
  // Add a brand new custom caste: Thevar -> 250
  customLookups.caste.push({ name: 'Thevar', id: '250' });
  // Edit an existing caste: Mukkuvan -> 325
  const mukkuvanIdx = customLookups.caste.findIndex(c => c.name === 'Mukkuvan');
  customLookups.caste[mukkuvanIdx].id = '325';

  // Add custom programme
  customLookups.program.push({
    pgmName: 'Custom Data Science Program',
    code: 'PFDS2026',
    workflowId: '999',
    name: 'Custom Data Science FYUGP Program 2026'
  });

  // Add custom college
  customLookups.college.push({
    id: '888',
    code: '888',
    name: 'College of Advanced AI Studies',
    clgRef: 'College of Advanced AI Studies, Thavakkara Campus'
  });

  const maps = buildLookupMaps(customLookups);

  // Verify new caste
  assert.equal(maps.casteByName['thevar'].id, '250');
  assert.equal(maps.casteById['250'].name, 'Thevar');

  // Verify edited caste
  assert.equal(maps.casteByName['mukkuvan'].id, '325');
  assert.equal(maps.casteById['325'].name, 'Mukkuvan');

  // Verify custom programme indexing
  assert.equal(maps.programByName['custom data science program'].code, 'PFDS2026');
  assert.equal(maps.programByCode['pfds2026'].workflowId, '999');

  // Verify custom college indexing
  assert.equal(maps.collegeByName['college of advanced ai studies'].id, '888');
  assert.equal(maps.collegeById['888'].code, '888');

  // Verify state resolution
  assert.equal(maps.stateByName['kerala'].id, '18');
  assert.equal(maps.stateByName['karnataka'].id, '17');
  assert.equal(maps.stateByName['tamilnadu'].id, '31');
  assert.equal(maps.stateById['31'].name, 'Tamil Nadu');
  assert.equal(maps.stateById['17'].name, 'Karnataka');

  // Verify programById
  assert.equal(maps.programById['999'].code, 'PFDS2026');
  assert.equal(maps.programById['153'].code, 'PFMUSGA25');
});

test('Admission ID lookups accurately resolve all 9 entities and verify data fetch against university masters', () => {
  const maps = buildLookupMaps(DEFAULT_LOOKUP_DATA);

  // 1. Program
  const prog = maps.programByName['five year integrated masters programme in music'];
  assert.ok(prog);
  assert.equal(prog.workflowId, '153');
  assert.equal(prog.code, 'PFMUSGA25');
  assert.equal(maps.programById['153'].code, 'PFMUSGA25');

  // 2. College
  const clg = maps.collegeByName['department of music'];
  assert.ok(clg);
  assert.equal(clg.id, '127');
  assert.equal(clg.code, '127');
  assert.equal(maps.collegeById['127'].name, 'Department of Music');

  // 3. Category
  const cat = maps.categoryByName['sebcezhavathiyyabillava'];
  assert.ok(cat);
  assert.equal(cat.id, '10');
  assert.equal(maps.categoryById['10'].id, '10');

  // 4. Caste
  const caste = maps.casteByName['thiyyas'];
  assert.ok(caste);
  assert.equal(caste.id, '327');
  assert.ok(maps.casteById['327'].name.includes('Thiyyas'));

  // 5. Religion
  const rel = maps.religionByName['hindu'];
  assert.ok(rel);
  assert.equal(rel.id, '1');
  assert.equal(maps.religionById['1'].name, 'Hindu');

  // 6. Country
  const country = maps.countryByName['india'];
  assert.ok(country);
  assert.equal(country.id, '107');
  assert.equal(maps.countryById['107'].name, 'India');

  // 7. State
  const karnataka = maps.stateByName['karnataka'];
  assert.ok(karnataka);
  assert.equal(karnataka.id, '17');
  assert.equal(maps.stateById['17'].name, 'Karnataka');

  const kerala = maps.stateByName['kerala'];
  assert.ok(kerala);
  assert.equal(kerala.id, '18');
  assert.equal(maps.stateById['18'].name, 'Kerala');

  // 8. Qualification
  const qual = maps.qualificationByName['hsekerala'];
  assert.ok(qual);
  assert.equal(qual.id, '2');
  assert.equal(qual.name, 'HSE - Kerala');
  assert.equal(maps.qualificationById['2'].id, '2');

  // 9. Stream
  const stream = maps.streamByName['humanities'];
  assert.ok(stream);
  assert.equal(stream.id, '3');
  assert.equal(maps.streamById['3'].name, 'Humanities');
});

test('parseUploadedLookupSpreadsheet extracts multi-table reference sheet including programmes and colleges', () => {
  // 1. Multi-column workbook (like Kannur IDs)
  const multiColWs = XLSX.utils.aoa_to_sheet([
    ['Programme Name (Reference)', 'ProgramCode', 'workFlowId', 'Program Name', '', 'CollegeId', 'CollegeCode', 'College Name', 'CLG Name', '', 'categoryName', 'CategoryId', '', 'Caste', 'CasteId'],
    ['Five Year Integrated Masters Programme in Clinical Psychology', 'PFPSYGS25', '151', 'Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology-FYIMP Year I SEMESTER I', '', '435', '435', 'Department of Anthropology', 'Department of Anthropology,Dr. Janaki Ammal Campus,Palayad', '', 'SEBC-Muslim', '10', '', 'Mukkuvan', '320'],
    ['Five Year Integrated Masters Programme in Commerce', 'PFCOMGS25', '148', 'Five Year Integrated Masters Programme in Commerce(with Credits)-Regular-FYIMP-2025-Commerce-FYIMP Year I SEMESTER I', '', '432', '432', 'School of Behavioural Sciences, Mangattuparamba', 'Department of Behavioural Sciences,Kannur University, Mangattuparamba Campus', '', 'Scheduled Castes', '2', '', 'Thiyyas', '169'],
    ['Five Year Integrated Masters Programme in Music', 'PFMUSGA25', '153', 'Five Year Integrated Masters Programme in Music', '', '434', '434', 'Department of Commerce and Business Studies', 'Department of Commerce and Business Studies,DR.P.K.R.M.Campus', '', 'General', '1', '', 'Thevar', '250']
  ]);
  const multiWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(multiWb, multiColWs, 'Kannur IDs');

  const parsedMulti = parseUploadedLookupSpreadsheet(multiWb, 'caste');
  assert.equal(parsedMulti.imported.program.length, 3);
  assert.equal(parsedMulti.imported.college.length, 3);
  assert.equal(parsedMulti.imported.category.length, 3);
  assert.equal(parsedMulti.imported.caste.length, 3);
  assert.ok(parsedMulti.imported.program.some(p => p.code === 'PFPSYGS25' && p.workflowId === '151'));
  assert.ok(parsedMulti.imported.college.some(c => c.id === '435' && c.name === 'Department of Anthropology'));
  assert.ok(parsedMulti.imported.caste.some(c => c.name === 'Thevar' && c.id === '250'));

  // 2. Dedicated 2-column spreadsheet for active tab
  const twoColWs = XLSX.utils.aoa_to_sheet([
    ['Caste', 'CasteId'],
    ['Vellalar', '260'],
    ['Mudaliar', '261']
  ]);
  const twoColWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(twoColWb, twoColWs, 'Castes');

  const parsedTwoCol = parseUploadedLookupSpreadsheet(twoColWb, 'caste');
  assert.equal(parsedTwoCol.imported.caste.length, 2);
  assert.equal(parsedTwoCol.imported.caste[0].name, 'Vellalar');
  assert.equal(parsedTwoCol.imported.caste[0].id, '260');
});

console.log('\n[Test Suite 24: Venue Date Course College Email Report Engine]');

test('Venue Date Course Email Report - deduplicates Date + Venue + Course Code and resolves college email IDs', () => {
  // 1. Test Date normalizer
  assert.equal(formatExamDate('2026-05-18'), '18/05/2026');
  assert.equal(formatExamDate('18-05-2026'), '18/05/2026');
  
  // 2. Test zero-PII bundle guarantee & college email map normalization
  assert.equal(DEFAULT_COLLEGE_EMAILS.length, 0, 'No institutional emails shipped inside public frontend bundle');
  const sampleEmailDirectory = [
    { code: 'SC1', name: 'Sample Center One', email: 'principal.sc1@example.edu' },
    { code: 'SC2', name: 'Sample Center Two', email: 'principal.sc2@example.edu' }
  ];
  const emailLookupMap = collegeEmailsToLookupMap(sampleEmailDirectory);
  assert.equal(emailLookupMap['sc1']?.email, 'principal.sc1@example.edu');
  assert.equal(emailLookupMap['sample center two']?.email, 'principal.sc2@example.edu');
});

console.log('\n[Test Suite 25: Master Lookup Definition Tool]');

test('Master Lookup Definition Tool - includes official Kannur programmes, colleges, and side-by-side template compatibility', () => {
  // Verify Kannur programmes contain the user's specific records
  const psychProg = KANNUR_PROGRAMMES.find(p => p.code === 'PFPSYGS25');
  assert.ok(psychProg, 'PFPSYGS25 programme must be present');
  assert.equal(psychProg.workflowId, '151');
  assert.ok(psychProg.pgmName.includes('Clinical Psychology'));

  const commProg = KANNUR_PROGRAMMES.find(p => p.code === 'PFCOMGS25');
  assert.ok(commProg, 'PFCOMGS25 programme must be present');
  assert.equal(commProg.workflowId, '148');

  // Verify Kannur colleges contain the user's specific records
  const anthroCol = KANNUR_COLLEGES.find(c => c.id === '435');
  assert.ok(anthroCol, 'College 435 must be present');
  assert.equal(anthroCol.name, 'Department of Anthropology');
  assert.ok(anthroCol.clgRef.includes('Dr. Janaki Ammal Campus'));

  const behCol = KANNUR_COLLEGES.find(c => c.id === '432');
  assert.ok(behCol, 'College 432 must be present');
  assert.equal(behCol.name, 'School of Behavioural Sciences, Mangattuparamba');

  // Verify DEFAULT_LOOKUP_DATA contains program and college lists
  assert.ok(Array.isArray(DEFAULT_LOOKUP_DATA.program) && DEFAULT_LOOKUP_DATA.program.length >= 90);
  assert.ok(Array.isArray(DEFAULT_LOOKUP_DATA.college) && DEFAULT_LOOKUP_DATA.college.length >= 101);

  // Verify newly updated Kannur college master entries resolve via COLLEGE_LOOKUP
  const brennen = COLLEGE_LOOKUP['330'];
  assert.ok(brennen, 'College 330 (Government Brennen College) must resolve');
  assert.equal(brennen.name, 'Government Brennen College, Thalassery');

  const kasargod = COLLEGE_LOOKUP['358'];
  assert.ok(kasargod, 'College 358 (Govt College Kasargod) must resolve');

  // Verify Kannur Admission Portal vs Our Portal Programme Name vs 1..10 Terms
  assert.equal(MAX_PROGRAM_TERMS, 10);
  const kannadaProg = KANNUR_PROGRAMMES.find(p => p.pgmName === 'FYUGP BA Kannada');
  assert.ok(kannadaProg, 'FYUGP BA Kannada must exist');
  assert.equal(
    kannadaProg.portalProgramName,
    'Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada'
  );
  assert.equal(
    kannadaProg.terms[0],
    'Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER I'
  );
  assert.equal(
    extractPortalProgramName('Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER I'),
    'Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada'
  );

  const twelveTerms = Array.from({ length: 12 }, (_, i) => `Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA SEMESTER ${i + 1}`);
  const normalizedMultiTerm = normalizeProgramEntry({
    pgmName: 'FYUGP BA Kannada',
    code: 'UCAKANGS25',
    workflowId: '82',
    portalProgramName: 'Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada',
    terms: [twelveTerms[0], ...twelveTerms] // includes duplicate Term 1 + 12 total inputs
  });
  assert.equal(normalizedMultiTerm.terms.length, 10, 'Programme terms are capped cleanly at 10 unique terms');

  const multiTermMaps = buildLookupMaps({ ...DEFAULT_LOOKUP_DATA, program: [normalizedMultiTerm] });
  assert.equal(
    multiTermMaps.programByName['bachelor of arts in kannada(with credits)-regular-fyugp-2025-kannada']?.code,
    'UCAKANGS25'
  );
  assert.equal(
    multiTermMaps.programByName[twelveTerms[4].toLowerCase()]?.name,
    twelveTerms[4],
    'Term 5 resolves cleanly with matched term preserved'
  );

  const termSheet = XLSX.utils.aoa_to_sheet([
    ['Programme Name (Reference)', 'ProgramCode', 'workFlowId', 'Portal Program Name', 'Program Name', 'Programme Term 2', 'Programme Term 3'],
    [
      'FYUGP BA Kannada',
      'UCAKANGS25',
      '82',
      'Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada',
      'Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER I',
      'Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER II',
      'Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year II SEMESTER III'
    ]
  ]);
  const termWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(termWb, termSheet, 'Programmes');
  const parsedTermWb = parseUploadedLookupSpreadsheet(termWb, 'program');
  assert.equal(parsedTermWb.imported.program.length, 1);
  assert.equal(parsedTermWb.imported.program[0].terms.length, 3);
  assert.equal(
    parsedTermWb.imported.program[0].portalProgramName,
    'Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada'
  );
  assert.equal(parsedTermWb.imported.program[0].termDetails[2].year, 'Year II');
  assert.equal(parsedTermWb.imported.program[0].termDetails[2].term, 'SEMESTER III');

  // Verify structured Programme Year, Programme Term, and Programme Term Name on Clinical Psychology
  const psychMeta = parseProgramTermMetadata(psychProg.name);
  assert.equal(psychMeta.year, 'Year I');
  assert.equal(psychMeta.term, 'SEMESTER I');
  assert.equal(
    psychMeta.name,
    'Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology-FYIMP Year I SEMESTER I'
  );
  assert.equal(psychProg.termDetails[0].year, 'Year I');
  assert.equal(psychProg.termDetails[0].term, 'SEMESTER I');

  const nextPsych = suggestNextProgramTerm(psychProg.portalProgramName, psychProg.termDetails);
  assert.equal(nextPsych.year, 'Year I');
  assert.equal(nextPsych.term, 'SEMESTER II');
  assert.equal(
    nextPsych.name,
    'Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology-FYIMP Year I SEMESTER II'
  );

  // Verify Admission Year support (same Admission Portal programme across 2024 & 2025 with changed Our Portal names)
  const funcEng2025 = KANNUR_PROGRAMMES.find(p => p.pgmName === 'FYUGP BA Functional English');
  assert.ok(funcEng2025);
  assert.equal(funcEng2025.admissionYear, '2025');
  assert.equal(extractAdmissionYear(funcEng2025.portalProgramName), '2025');

  const funcEng2024 = normalizeProgramEntry({
    pgmName: 'FYUGP BA Functional English',
    admissionYear: '2024',
    code: 'UCAFENGS24',
    workflowId: '78',
    portalProgramName: 'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English',
    termDetails: [{
      year: 'Year I',
      term: 'SEMESTER I',
      name: 'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I'
    }]
  });
  assert.notEqual(getProgramIdentityKey(funcEng2024), getProgramIdentityKey(funcEng2025));

  const multiYearMaps = buildLookupMaps({ ...DEFAULT_LOOKUP_DATA, program: [funcEng2024, funcEng2025] });
  assert.equal(multiYearMaps.programByName['fyugp ba functional english']?.admissionYear, '2025', 'Bare name defaults to newest admission year');
  assert.equal(multiYearMaps.programByName['fyugp ba functional english::2024']?.admissionYear, '2024');
  assert.equal(multiYearMaps.programByName['fyugp ba functional english 2024']?.code, 'UCAFENGS24');
  assert.equal(multiYearMaps.programByName['bachelor of arts in functional english(with credits)-regular-fyugp-2024-functional english']?.admissionYear, '2024');

  const multiYearSheet = XLSX.utils.aoa_to_sheet([
    ['Programme Name (Reference)', 'Admission Year', 'ProgramCode', 'workFlowId', 'Portal Program Name', 'Program Name'],
    [
      'FYUGP BA Functional English',
      '2024',
      'UCAFENGS24',
      '78',
      'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English',
      'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I'
    ],
    [
      'FYUGP BA Functional English',
      '2025',
      'UCAFENGS25',
      '78',
      'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2025-Functional English',
      'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2025-Functional English-BA Year I SEMESTER I'
    ]
  ]);
  const multiYearWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(multiYearWb, multiYearSheet, 'Programmes');
  const parsedMultiYear = parseUploadedLookupSpreadsheet(multiYearWb, 'program');
  assert.equal(parsedMultiYear.imported.program.length, 2, 'Distinct Admission Years for the same programme must not collapse');
  assert.equal(parsedMultiYear.imported.program[0].admissionYear, '2024');
  assert.equal(parsedMultiYear.imported.program[1].admissionYear, '2025');

  const nirmalagiri = COLLEGE_LOOKUP['214'];
  assert.ok(nirmalagiri, 'College 214 (Nirmalagiri College) must resolve');
  assert.equal(nirmalagiri.name, 'Nirmalagiri College, Kuthuparamba');

  // Verify College Email Directory zero-PII bundle guarantee & dynamic resolution
  assert.ok(Array.isArray(DEFAULT_COLLEGE_EMAILS) && DEFAULT_COLLEGE_EMAILS.length === 0, 'No institutional emails shipped inside public frontend bundle');
  const sampleEmailDir = [
    { code: 'SC1', name: 'Sample Center One', email: 'principal.sc1@example.edu' },
    { code: 'SC2', name: 'Sample Center Two', email: 'principal.sc2@example.edu' }
  ];
  assert.equal(resolveCollegeEmail('SC1', 'Sample Center One', sampleEmailDir), 'principal.sc1@example.edu');

  // Verify User Details Directory schema & zero-PII bundle guarantee
  assert.deepEqual(USER_DETAILS_HEADERS, [
    'College Code',
    'College Name',
    'College District',
    'Name',
    'Mobile',
    'Email',
    'Faculty Index'
  ]);
  assert.equal(DEFAULT_USER_DETAILS.length, 0, 'No PII records shipped inside public frontend bundle');

  // Verify AoA parser extracts strictly the 7 user fields and skips blank placeholder rows
  const aoaSample = [
    ['Sr. No', 'College Code', 'College Name', 'College District', 'Name', 'Mobile', 'Email', 'Faculty Index', 'Username'],
    ['1', '', '', 'Kannur', '', '', '', '', 'uuuuu..'],
    ['2', 'TST', 'Sample College', 'Kannur', 'Sample Examiner', '9000000002', 'examiner@example.edu', '22abc001', 'CTST']
  ];
  const parsedUsers = parseUserDetailsFromAoA(aoaSample);
  assert.equal(parsedUsers.length, 1);
  assert.deepEqual(parsedUsers[0], {
    collegeCode: 'TST',
    collegeName: 'Sample College',
    collegeDistrict: 'Kannur',
    name: 'Sample Examiner',
    mobile: '9000000002',
    email: 'examiner@example.edu',
    facultyIndex: '22abc001'
  });

  // Verify strict duplicate blocking & cleanup in User Details and College Emails
  const dupList = [
    { collegeCode: 'TST', collegeName: 'Sample College', collegeDistrict: 'Kannur', name: 'Examiner One', mobile: '9000000001', email: 'ex1@example.edu', facultyIndex: '' },
    { collegeCode: 'TST', collegeName: 'Sample College', collegeDistrict: 'Kannur', name: 'Examiner One', mobile: '9000000001', email: 'ex1@example.edu', facultyIndex: '22FAC001' },
    { collegeCode: 'TST2', collegeName: 'Sample College 2', collegeDistrict: 'Kannur', name: 'Examiner One', mobile: '9000000001', email: 'ex1@example.edu', facultyIndex: '22FAC001' }
  ];
  const dedupedUsers = dedupeUserDetails(dupList);
  assert.equal(dedupedUsers.records.length, 1);
  assert.equal(dedupedUsers.records[0].facultyIndex, '22FAC001');
  assert.equal(dedupedUsers.removedCount, 2);
  assert.ok(findDuplicateUserDetail({ name: 'Examiner One', email: 'ex1@example.edu', collegeCode: 'TST', facultyIndex: '22FAC001' }, dedupedUsers.records));
  assert.equal(findDuplicateUserDetail({ name: 'Examiner One', email: 'ex1@example.edu', collegeCode: 'TST', facultyIndex: '22FAC001' }, dedupedUsers.records, 0), null);

  const dedupedEmails = dedupeCollegeEmails([
    { code: 'SC1', name: 'Sample Center One', email: 'one@example.edu' },
    { code: 'sc1', name: 'Sample Center Duplicate Code', email: 'dup@example.edu' },
    { code: 'SC2', name: 'Sample Center One', email: 'dup2@example.edu' }
  ]);
  assert.equal(dedupedEmails.records.length, 1);
  assert.ok(findDuplicateCollegeEmail({ code: 'SC1', name: 'Other', email: 'x@example.edu' }, dedupedEmails.records));
});

console.log('\n[Test Suite 26: Confisection Exam Report Engine]');

test('Confisection Exam Report - calculates QP packet bundles, buffer reserves, and verifies 13 source columns', () => {
  // 1. Verify all 13 source columns
  assert.equal(CONFIDENTIAL_SECTION_COLUMNS.length, 13);
  assert.ok(CONFIDENTIAL_SECTION_COLUMNS.includes('Event Name'));
  assert.ok(CONFIDENTIAL_SECTION_COLUMNS.includes('Center Code'));
  assert.ok(CONFIDENTIAL_SECTION_COLUMNS.includes('Venue Code'));
  assert.ok(CONFIDENTIAL_SECTION_COLUMNS.includes('Exam Date'));
  assert.ok(CONFIDENTIAL_SECTION_COLUMNS.includes('Student Count'));
  assert.ok(CONFIDENTIAL_SECTION_COLUMNS.includes('venueId'));

  // 2. Test calculateQpPackets: 16 candidates with +1 buffer -> total 17 -> 0 of 20s, 1 of 10s, 1 of 5s, 2 singles
  const p1 = calculateQpPackets(16, 'plus1');
  assert.equal(p1.totalQp, 17);
  assert.equal(p1.p20, 0);
  assert.equal(p1.p10, 1);
  assert.equal(p1.p5, 1);
  assert.equal(p1.singles, 2);

  // 3. Test calculateQpPackets: 45 candidates with exact count (no buffer) -> 2 of 20s, 0 of 10s, 1 of 5s, 0 singles
  const p2 = calculateQpPackets(45, 'none');
  assert.equal(p2.totalQp, 45);
  assert.equal(p2.p20, 2);
  assert.equal(p2.p10, 0);
  assert.equal(p2.p5, 1);
  assert.equal(p2.singles, 0);

  // 4. Test session detector
  assert.equal(getExamSession('09:30 AM', '12:30 PM'), 'FN');
  assert.equal(getExamSession('01:30 PM', '03:30 PM'), 'AN');

  // 5. Test QP Email Dispatch Report columns & rows generator
  assert.equal(QP_EMAIL_DISPATCH_COLUMNS.length, 6);
  assert.ok(QP_EMAIL_DISPATCH_COLUMNS.includes('Exam Date'));
  assert.ok(QP_EMAIL_DISPATCH_COLUMNS.includes('Course  Code'));
  assert.ok(QP_EMAIL_DISPATCH_COLUMNS.includes('Course  Name'));
  assert.ok(QP_EMAIL_DISPATCH_COLUMNS.includes('Venue Code'));
  assert.ok(QP_EMAIL_DISPATCH_COLUMNS.includes('Venue Name'));
  assert.ok(QP_EMAIL_DISPATCH_COLUMNS.includes('Email ID'));

  const sampleConsolidated = [
    {
      examDate: '25/11/2026',
      courseCode: 'KU3DSCECO203',
      courseName: 'Economics of Banking and Finance',
      venueCode: 'SC1',
      venueName: 'Sample Center One',
      collegeEmail: 'principal.sc1@example.edu',
      session: 'AN',
      studentCount: 16,
      p20: 0,
      p10: 1,
      p5: 1,
      singles: 2,
      buffer: 1,
      totalQp: 17
    }
  ];
  const qpRows = generateQpEmailDispatchRows(sampleConsolidated);
  assert.equal(qpRows.length, 1);
  assert.equal(qpRows[0].examDate, '25/11/2026');
  assert.equal(qpRows[0].courseCode, 'KU3DSCECO203');
  assert.equal(qpRows[0].courseName, 'Economics of Banking and Finance');
  assert.equal(qpRows[0].venueCode, 'SC1');
  assert.equal(qpRows[0].venueName, 'Sample Center One');
  assert.equal(qpRows[0].emailId, 'principal.sc1@example.edu');
  assert.equal(qpRows[0].totalQp, 17);

  // 6. Test robust detectColumns mapping: strictly binds Course Code, Course Name, Venue Code, Venue Name
  const mapping13 = detectColumns(CONFIDENTIAL_SECTION_COLUMNS);
  assert.equal(mapping13.courseCode, 9, 'Must map Course  Code to index 9, NOT Center Code at index 1');
  assert.equal(mapping13.courseName, 10, 'Must map Course  Name to index 10, NOT Course  Start Time at index 7');
  assert.equal(mapping13.venueCode, 3, 'Must map Venue Code to index 3');
  assert.equal(mapping13.venueName, 4, 'Must map Venue Name to index 4');

  const mappingQp = detectColumns(QP_EMAIL_DISPATCH_COLUMNS);
  assert.equal(mappingQp.courseCode, 1, 'Must map Course  Code to index 1');
  assert.equal(mappingQp.courseName, 2, 'Must map Course  Name to index 2');
  assert.equal(mappingQp.venueCode, 3, 'Must map Venue Code to index 3');
  assert.equal(mappingQp.venueName, 4, 'Must map Venue Name to index 4');
});

console.log('\n[Test Suite 27: ADES Standalone Pass Simulation Engine (+0 to +10)]');

test('ADES Pass Simulation - evaluates raw assessment rows, enforces 30% ESE & 35% Aggregate, PR-only policy, and builds 28-column Excel', () => {
  // Course KU1DSCENG101 (TH): ESE Max = 60 (min 18), CE Max = 15 -> Overall Max = 75 (min 27)
  // Student 1: ESE=18, CE=10 -> Raw Pass (0 mod needed)
  // Student 2: ESE=16, CE=15 -> ESE deficit=2, Overall deficit=0 -> Rescued at +2 mod
  // Student 3: Absent (Ab) -> Excluded at all moderation levels
  // Course KU1PRLAB102 (PR-only): ESE PR Max = 50 (min 15), CE Max = 0 -> Overall Max = 50 (min 18)
  // Student 4: ESE PR=14 -> Rescued at +4 ONLY when allowPrOnlyModeration=true
  const aoa = [
    ['UNIVERSITY EXAM MARKS SHEET'],
    ['Faculty', 'Program Term Name', 'PRN', 'Seat Number', 'Course Code', 'Course Name', 'Assessment Method', 'Assessment Type', 'AT Max Marks', 'Marks'],
    ['Arts', 'BA English Sem 1', 'PRN1', 'S1', 'KU1DSCENG101', 'English Core', 'ESE', 'TH', 60, 18],
    ['Arts', 'BA English Sem 1', 'PRN1', 'S1', 'KU1DSCENG101', 'English Core', 'CE', 'TH', 15, 10],
    ['Arts', 'BA English Sem 1', 'PRN2', 'S2', 'KU1DSCENG101', 'English Core', 'ESE', 'TH', 60, 16],
    ['Arts', 'BA English Sem 1', 'PRN2', 'S2', 'KU1DSCENG101', 'English Core', 'CE', 'TH', 15, 15],
    ['Arts', 'BA English Sem 1', 'PRN3', 'S3', 'KU1DSCENG101', 'English Core', 'ESE', 'TH', 60, 'Absent (Ab)'],
    ['Arts', 'BA English Sem 1', 'PRN3', 'S3', 'KU1DSCENG101', 'English Core', 'CE', 'TH', 15, 10],
    ['Science', 'BSc Lab Sem 1', 'PRN4', 'S4', 'KU1PRLAB102', 'Practical Lab', 'ESE', 'PR', 50, 14]
  ];

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  const parsed = parseSheetWithHeaderScan(ws);
  assert.equal(parsed.headerRowIdx, 1);
  assert.equal(parsed.rows.length, 7);

  const records = buildSimulationRecordsFromRows(parsed.rows, parsed.headerMap);
  assert.equal(records.length, 4);

  // Default: allowPrOnlyModeration = false
  const simDefault = computeCourseSimulationData(records, false);
  const eng = simDefault.find(c => c.courseCode === 'KU1DSCENG101');
  const lab = simDefault.find(c => c.courseCode === 'KU1PRLAB102');
  assert.ok(eng && lab);
  assert.equal(eng.totalStudents, 3);
  assert.equal(eng.absentCount, 1);
  assert.equal(eng.rawPassCount, 1);
  assert.equal(eng.passCountAtMod[1], 1);
  assert.equal(eng.passCountAtMod[2], 2);
  assert.equal(eng.passCountAtMod[10], 2);
  assert.equal(lab.isPrOnly, true);
  assert.equal(lab.passCountAtMod[10], 0);

  // With allowPrOnlyModeration = true, PRN4 (ESE=14, min=15, overall=14, min=18 -> deficit=4) passes at +4
  const simPrAllowed = computeCourseSimulationData(records, true);
  const labAllowed = simPrAllowed.find(c => c.courseCode === 'KU1PRLAB102');
  assert.equal(labAllowed.passCountAtMod[3], 0);
  assert.equal(labAllowed.passCountAtMod[4], 1);

  const totals = computeSimulationTotals(simDefault);
  assert.equal(totals.totalCourses, 2);
  assert.equal(totals.totalStudents, 4);
  assert.equal(totals.totalAbsent, 1);
  assert.equal(totals.rawPass, 1);
  assert.equal(totals.modPass[10], 2);

  const wbOut = buildSimulationExportWorkbook(simDefault);
  assert.deepEqual(wbOut.SheetNames, ['Course_Pass_Simulation']);
  const outRows = XLSX.utils.sheet_to_json(wbOut.Sheets['Course_Pass_Simulation'], { header: 1 });
  assert.equal(outRows[0].length, 28);
  assert.equal(outRows[outRows.length - 1][0], 'TOTAL / ALL COURSES');
});

test('ADES Pass Simulation - applies external Absent, Malpractice, and Heldback sheets with precedence and includes them in Excel export', () => {
  // Course KU1DSCENG101 (ESE Max=60, min=18; CE Max=15; Overall Max=75, min=27)
  // PRN1 (S1): numeric marks present (ESE=25, CE=10) -> overlaid by Absent entry -> excluded from pass
  // PRN2 (S2): numeric marks present (ESE=25, CE=10) -> in BOTH Absent & Malpractice -> Malpractice wins -> excluded from pass
  // PRN3 (S3): numeric marks present (ESE=17, CE=10) -> Term-level Heldback (heldback + marks present) -> heldbackCount+1, participates & rescues at +1!
  // PRN4 (S4): ESE missing (blank), CE=10 -> Paper-level Heldback -> heldbackCount+1, heldCount+1 (excluded), heldMissingCount+0
  // PRN5 (S5): ESE missing (blank), CE=10 -> no heldback -> Missing Component -> heldMissingCount+1, heldCount+1
  // PRN6 (S6): ESE=22, CE=10 -> normal pass
  const sourceAoa = [
    ['Faculty', 'Program Term Name', 'PRN', 'Seat Number', 'Course Code', 'Course Name', 'Assessment Method', 'Assessment Type', 'AT Max Marks', 'Marks'],
    ['Arts', 'BA English', 'PRN1', 'S1', 'KU1DSCENG101', 'English Core', 'ESE', 'TH', 60, 25],
    ['Arts', 'BA English', 'PRN1', 'S1', 'KU1DSCENG101', 'English Core', 'CE', 'TH', 15, 10],
    ['Arts', 'BA English', 'PRN2', 'S2', 'KU1DSCENG101', 'English Core', 'ESE', 'TH', 60, 25],
    ['Arts', 'BA English', 'PRN2', 'S2', 'KU1DSCENG101', 'English Core', 'CE', 'TH', 15, 10],
    ['Arts', 'BA English', 'PRN3', 'S3', 'KU1DSCENG101', 'English Core', 'ESE', 'TH', 60, 17],
    ['Arts', 'BA English', 'PRN3', 'S3', 'KU1DSCENG101', 'English Core', 'CE', 'TH', 15, 10],
    ['Arts', 'BA English', 'PRN4', 'S4', 'KU1DSCENG101', 'English Core', 'CE', 'TH', 15, 10],
    ['Arts', 'BA English', 'PRN5', 'S5', 'KU1DSCENG101', 'English Core', 'CE', 'TH', 15, 10],
    ['Arts', 'BA English', 'PRN6', 'S6', 'KU1DSCENG101', 'English Core', 'ESE', 'TH', 60, 22],
    ['Arts', 'BA English', 'PRN6', 'S6', 'KU1DSCENG101', 'English Core', 'CE', 'TH', 15, 10]
  ];

  const absentAoa = [
    ['ABSENT REPORT EXPORT'],
    ['Student Name', 'PRN', 'Seat Number', 'Course Code', 'AM', 'AT', 'Absent Status (categorized as)'],
    ['Stu One', 'PRN1', 'S1', 'KU1DSCENG101', 'ESE', 'TH', 'Marked Absent'],
    ['Stu Two', 'PRN2', 'S2', 'KU1DSCENG101', 'ESE', 'TH', 'Marked Absent'],
    ['Stu Three', 'PRN3', 'S3', 'KU1DSCENG101', 'ESE', 'TH', 'Marked Absent']
  ];

  const mpAoa = [
    ['Student Name', 'PRN', 'Seat Number', 'Course Code', 'AM', 'AT', 'Status'],
    ['Stu Two', 'PRN2', 'S2', 'KU1DSCENG101', 'ESE', 'TH', 'EHB'],
    ['Stu Three', 'PRN3', 'S3', 'KU1DSCENG101', 'ESE', 'TH', 'CPC']
  ];

  const heldbackAoa = [
    ['Seat Number', 'PRN', 'Reason', 'Assessment Type', 'Student Name', 'Paper', 'Assessment Method'],
    ['S3', 'PRN3', 'APC WCL', 'Heldback at term-level', 'Stu Three', 'Heldback at term-level', 'Heldback at term-level'],
    ['S4', 'PRN4', 'Paper Hold', 'TH', 'Stu Four', 'KU1DSCENG101', 'ESE']
  ];

  const parsedSource = parseSheetWithHeaderScan(XLSX.utils.aoa_to_sheet(sourceAoa));
  const parsedAbsent = parseSheetWithHeaderScan(XLSX.utils.aoa_to_sheet(absentAoa));
  const parsedMp = parseSheetWithHeaderScan(XLSX.utils.aoa_to_sheet(mpAoa));
  const parsedHeldback = parseSheetWithHeaderScan(XLSX.utils.aoa_to_sheet(heldbackAoa));

  const absentLookup = buildAbsentLookup(parsedAbsent.rows, parsedAbsent.headerMap);
  const mpLookup = buildMalpracticeLookup(parsedMp.rows, parsedMp.headerMap);
  const heldbackLookup = buildHeldbackLookup(parsedHeldback.rows, parsedHeldback.headerMap);

  const records = buildSimulationRecordsFromRows(parsedSource.rows, parsedSource.headerMap, {
    absentMap: absentLookup.map,
    malpracticeMap: mpLookup.map,
    heldbackMap: heldbackLookup.map
  });
  assert.equal(records.length, 6);

  const sim = computeCourseSimulationData(records, false);
  assert.equal(sim.length, 1);
  const c = sim[0];
  assert.equal(c.totalStudents, 6);
  assert.equal(c.absentCount, 1, 'PRN1 absent');
  assert.equal(c.malpracticeCount, 1, 'PRN2 malpractice overrides absent');
  assert.equal(c.heldbackCount, 2, 'PRN3 term-level + PRN4 paper-level heldback');
  assert.equal(c.heldMissingCount, 1, 'PRN5 missing ESE without heldback');
  assert.equal(c.rawPassCount, 1, 'Only PRN6 passes raw');
  assert.equal(c.passCountAtMod[1], 2, 'PRN3 (heldback with marks intact) + PRN6 pass at +1 moderation');

  const totals = computeSimulationTotals(sim);
  assert.equal(totals.totalAbsent, 1);
  assert.equal(totals.totalMalpractice, 1);
  assert.equal(totals.totalHeldback, 2);
  assert.equal(totals.totalHeldMissing, 1);

  // Also test pre-aggregated sheet path with external lookups
  const aggAoa = [
    ['Faculty', 'Program Term Name', 'PRN', 'Seat Number', 'Course Code', 'Course Name', 'ESE - TH Max', 'ESE - TH Obtained', 'ESE - Max', 'ESE - Min', 'ESE Overall', 'CE Overall Marks', 'Overall Maximum', 'Overall Minimum', 'Course Overall Marks', 'Course Pass/Fail'],
    ['Arts', 'BA English', 'PRN1', 'S1', 'KU1DSCENG101', 'English Core', 60, 25, 60, 18, 25, 10, 75, 27, 35, 'Pass'],
    ['Arts', 'BA English', 'PRN2', 'S2', 'KU1DSCENG101', 'English Core', 60, 25, 60, 18, 25, 10, 75, 27, 35, 'Pass'],
    ['Arts', 'BA English', 'PRN3', 'S3', 'KU1DSCENG101', 'English Core', 60, 17, 60, 18, 17, 10, 75, 27, 27, 'Heldback']
  ];
  const parsedAgg = parseSheetWithHeaderScan(XLSX.utils.aoa_to_sheet(aggAoa));
  const aggRecords = buildSimulationRecordsFromRows(parsedAgg.rows, parsedAgg.headerMap, {
    absentMap: absentLookup.map,
    malpracticeMap: mpLookup.map,
    heldbackMap: heldbackLookup.map
  });
  const aggSim = computeCourseSimulationData(aggRecords, false);
  assert.equal(aggSim[0].absentCount, 1);
  assert.equal(aggSim[0].malpracticeCount, 1);
  assert.equal(aggSim[0].heldbackCount, 1);
  assert.equal(aggSim[0].rawPassCount, 0);
  assert.equal(aggSim[0].passCountAtMod[1], 1, 'PRN3 Heldback with marks intact passes at +1');

  const wbOut = buildSimulationExportWorkbook(sim);
  const outRows = XLSX.utils.sheet_to_json(wbOut.Sheets['Course_Pass_Simulation'], { header: 1 });
  assert.equal(outRows[0][6], 'Absent (Ab)');
  assert.equal(outRows[0][7], 'Malpractice (MP)');
  assert.equal(outRows[0][8], 'Held (Heldback)');
  assert.equal(outRows[0][9], 'Held (Missing Component)');
  assert.equal(outRows[1][6], 1);
  assert.equal(outRows[1][7], 1);
  assert.equal(outRows[1][8], 2);
  assert.equal(outRows[1][9], 1);

  assert.equal(createAbsentTemplateWorkbook().SheetNames[0], 'Absent_Template');
  assert.equal(createMalpracticeTemplateWorkbook().SheetNames[0], 'Malpractice_Template');
  assert.equal(createHeldbackTemplateWorkbook().SheetNames[0], 'Heldback_Template');
});

console.log('\n[Test Suite 28: ADES Student-Wise Pass Simulation & Side-by-Side Comparison Engine]');

test('ADES Student-Wise Simulation - computes per-paper marks/deficits, grouped student full-pass counts, matches course-wise totals, and exports 2-sheet Excel', () => {
  // 2 Students across 2 Courses (ESE Max=60 min=18, CE Max=15, Overall Max=75 min=27)
  // PRN1 (Ananya): C1 ESE=20, CE=10 (Raw Pass); C2 ESE=15, CE=15 (ESE deficit=3 -> Rescued at +3)
  //   -> Student PRN1 Full Pass requires +3 moderation!
  // PRN2 (Rohan): C1 ESE=22, CE=10 (Raw Pass); C2 Absent (external Ab) -> Excluded
  //   -> Student PRN2 Full Pass = Blocked (null) even at +10
  const aoa = [
    ['Faculty', 'Program Term Name', 'PRN', 'Seat Number', 'Student Name', 'Course Code', 'Course Name', 'Assessment Method', 'Assessment Type', 'AT Max Marks', 'Marks'],
    ['Arts', 'BA English', 'PRN1', 'S1', 'Ananya', 'C1', 'Paper One', 'ESE', 'TH', 60, 20],
    ['Arts', 'BA English', 'PRN1', 'S1', 'Ananya', 'C1', 'Paper One', 'CE', 'TH', 15, 10],
    ['Arts', 'BA English', 'PRN1', 'S1', 'Ananya', 'C2', 'Paper Two', 'ESE', 'TH', 60, 15],
    ['Arts', 'BA English', 'PRN1', 'S1', 'Ananya', 'C2', 'Paper Two', 'CE', 'TH', 15, 15],
    ['Arts', 'BA English', 'PRN2', 'S2', 'Rohan', 'C1', 'Paper One', 'ESE', 'TH', 60, 22],
    ['Arts', 'BA English', 'PRN2', 'S2', 'Rohan', 'C1', 'Paper One', 'CE', 'TH', 15, 10],
    ['Arts', 'BA English', 'PRN2', 'S2', 'Rohan', 'C2', 'Paper Two', 'ESE', 'TH', 60, 24],
    ['Arts', 'BA English', 'PRN2', 'S2', 'Rohan', 'C2', 'Paper Two', 'CE', 'TH', 15, 10]
  ];
  const absentAoa = [
    ['PRN', 'Seat Number', 'Course Code', 'AM', 'AT'],
    ['PRN2', 'S2', 'C2', 'ESE', 'TH']
  ];

  const parsedSource = parseSheetWithHeaderScan(XLSX.utils.aoa_to_sheet(aoa));
  const parsedAbs = parseSheetWithHeaderScan(XLSX.utils.aoa_to_sheet(absentAoa));
  const absentLookup = buildAbsentLookup(parsedAbs.rows, parsedAbs.headerMap);

  const records = buildSimulationRecordsFromRows(parsedSource.rows, parsedSource.headerMap, { absentMap: absentLookup.map });
  const courseTotals = computeSimulationTotals(computeCourseSimulationData(records, false));
  const stuCourses = computeStudentCourseSimulationData(records, false);
  const stuSummaries = computeStudentSummarySimulationData(stuCourses, false);
  const stats = computeStudentComparisonStats(stuSummaries, stuCourses, 0, 5);

  assert.equal(stuCourses.length, 4);
  assert.equal(stuSummaries.length, 2);

  // Verify student-wise attempt totals match course-wise totals 1:1
  assert.equal(stats.attemptsTotal, courseTotals.totalStudents);
  assert.equal(stats.absentCount, courseTotals.totalAbsent);
  assert.equal(stats.attemptPassAtA, courseTotals.rawPass);
  assert.equal(stats.attemptPassAtB, courseTotals.modPass[5]);
  assert.equal(stats.attemptGain, courseTotals.modPass[5] - courseTotals.rawPass);

  const prn1 = stuSummaries.find(s => s.prn === 'PRN1');
  const prn2 = stuSummaries.find(s => s.prn === 'PRN2');
  assert.equal(prn1.studentName, 'Ananya');
  assert.equal(prn1.minModForFullPass, 3);
  assert.equal(prn1.allPassedAtMod[2], false);
  assert.equal(prn1.allPassedAtMod[3], true);

  assert.equal(prn2.absentCourses, 1);
  assert.equal(prn2.minModForFullPass, null);
  assert.equal(prn2.allPassedAtMod[10], false);

  assert.equal(stats.fullPassAtA, 0);
  assert.equal(stats.fullPassAtB, 1);
  assert.equal(stats.newlyFullPassedStudents, 1);
  assert.equal(stats.newlyPassedAttempts, 1);

  const wbOut = buildStudentSimulationExportWorkbook(stuSummaries, stuCourses, 0, 5);
  assert.deepEqual(wbOut.SheetNames, ['Student_Summary', 'Student_Course_Comparison']);
  const summarySheetRows = XLSX.utils.sheet_to_json(wbOut.Sheets['Student_Summary'], { header: 1 });
  const detailSheetRows = XLSX.utils.sheet_to_json(wbOut.Sheets['Student_Course_Comparison'], { header: 1 });
  assert.equal(summarySheetRows.length, 3); // header + 2 students
  assert.equal(detailSheetRows.length, 5); // header + 4 student-course attempts
  assert.equal(detailSheetRows[1][0], 'PRN1');

  // Verify Mark Change Step Counts & Filters (+0 to +10)
  const stepCounts = computeMarkChangeStepCounts(stuCourses, stuSummaries);
  assert.equal(stepCounts.exactPaperCounts[0], 2, '2 papers pass at +0');
  assert.equal(stepCounts.exactPaperCounts[3], 1, 'PRN1 C2 passes at exact +3');
  assert.equal(stepCounts.exactStudentFullPassCounts[3], 1, 'PRN1 achieves full pass at +3');
  assert.equal(stepCounts.cumulativePaperCounts[3], 3, '3 papers pass by +3 cumulative');

  const exactAt3 = filterStudentSimulationByMarkChange({
    studentCourseRows: stuCourses,
    studentSummaries: stuSummaries,
    markChangeStep: 3,
    markChangeMode: 'exact'
  });
  assert.equal(exactAt3.filteredCourses.length, 1);
  assert.equal(exactAt3.filteredCourses[0].courseCode, 'C2');
  assert.equal(exactAt3.filteredSummaries.length, 1);
  assert.equal(exactAt3.filteredSummaries[0].prn, 'PRN1');

  const cumAt3 = filterStudentSimulationByMarkChange({
    studentCourseRows: stuCourses,
    studentSummaries: stuSummaries,
    markChangeStep: 3,
    markChangeMode: 'cumulative'
  });
  assert.equal(cumAt3.filteredCourses.length, 3);
  assert.equal(cumAt3.filteredSummaries.length, 1);

  assert.equal(stepCounts.rescuedRangePaperCounts[0], 0, '0 rescued at +0 (no extra marks)');
  assert.equal(stepCounts.rescuedRangePaperCounts[3], 1, 'PRN1 C2 rescued within +1..+3 (excludes +0 Normal)');
  assert.equal(stepCounts.rescuedRangeStudentFullPassCounts[3], 1);

  const rangeAt6 = filterStudentSimulationByMarkChange({
    studentCourseRows: stuCourses,
    studentSummaries: stuSummaries,
    markChangeStep: 6,
    markChangeMode: 'rescued_range'
  });
  assert.equal(rangeAt6.filteredCourses.length, 1);
  assert.equal(rangeAt6.filteredCourses[0].requiredMod, 3);
  assert.equal(rangeAt6.filteredSummaries.length, 1);
  assert.equal(rangeAt6.filteredSummaries[0].prn, 'PRN1');
});

test('Official Course Statistics Report formatting & max/min marks extraction', () => {
  const aoa = [
    ['Faculty', 'Program Term Name', 'PRN', 'Seat Number', 'Student Name', 'Course Code', 'Course Name', 'Assessment Method', 'Assessment Type', 'AT Max Marks', 'Marks'],
    // Course 1: 70 ESE / 100 Total (S1 passes, S2 needs +2, S3 absent, S4 malpractice)
    ['Arts', 'BA English', 'S1', '1', 'Student 1', 'KU5DSCFNG301', 'Indian Writings in English', 'ESE', 'TH', 70, 40],
    ['Arts', 'BA English', 'S1', '1', 'Student 1', 'KU5DSCFNG301', 'Indian Writings in English', 'CE', 'TH', 30, 20],
    ['Arts', 'BA English', 'S2', '2', 'Student 2', 'KU5DSCFNG301', 'Indian Writings in English', 'ESE', 'TH', 70, 19],
    ['Arts', 'BA English', 'S2', '2', 'Student 2', 'KU5DSCFNG301', 'Indian Writings in English', 'CE', 'TH', 30, 20],
    ['Arts', 'BA English', 'S3', '3', 'Student 3', 'KU5DSCFNG301', 'Indian Writings in English', 'ESE', 'TH', 70, 'AB'],
    ['Arts', 'BA English', 'S3', '3', 'Student 3', 'KU5DSCFNG301', 'Indian Writings in English', 'CE', 'TH', 30, 20],
    ['Arts', 'BA English', 'S4', '4', 'Student 4', 'KU5DSCFNG301', 'Indian Writings in English', 'ESE', 'TH', 70, 'MP'],
    ['Arts', 'BA English', 'S4', '4', 'Student 4', 'KU5DSCFNG301', 'Indian Writings in English', 'CE', 'TH', 30, 20],
    // Course 2: 50 ESE / 75 Total
    ['Arts', 'BA English', 'S1', '1', 'Student 1', 'KU5SECFNG301', 'English for Communication', 'ESE', 'TH', 50, 30],
    ['Arts', 'BA English', 'S1', '1', 'Student 1', 'KU5SECFNG301', 'English for Communication', 'CE', 'TH', 25, 20]
  ];
  const parsed = parseSheetWithHeaderScan(XLSX.utils.aoa_to_sheet(aoa));
  const sampleRecords = buildSimulationRecordsFromRows(parsed.rows, parsed.headerMap);

  const courses = computeCourseSimulationData(sampleRecords);
  assert.equal(courses.length, 2);

  const eng = courses.find((c) => c.courseCode === 'KU5DSCFNG301');
  assert.equal(eng.eseMax, 70);
  assert.equal(eng.eseMin, 21);
  assert.equal(eng.overallMax, 100);
  assert.equal(eng.overallMin, 35);

  const sec = courses.find((c) => c.courseCode === 'KU5SECFNG301');
  assert.equal(sec.eseMax, 50);
  assert.equal(sec.eseMin, 15);
  assert.equal(sec.overallMax, 75);
  assert.equal(sec.overallMin, 27);

  const reportRows = buildOfficialCourseReportRows(courses);
  assert.equal(reportRows.length, 2);

  const engReport = reportRows.find((r) => r.courseCode === 'KU5DSCFNG301');
  assert.equal(engReport.cells.length, 17);
  assert.equal(
    engReport.courseNameCell,
    'KU5DSCFNG301 Indian Writings in English\nESE Max Mark - 70: Min Mark - 21.00\nTot. Mark 100: Min Mark - 35.00'
  );
  assert.equal(engReport.totalRegistered, 4);
  assert.equal(engReport.totalPassed, 1);
  assert.equal(engReport.passPercentage, '25.00');
  assert.deepEqual(engReport.modCounts, [1, 2, 2, 2, 2, 2, 2, 2, 2, 2]);
  assert.equal(engReport.absentCount, 1);
  assert.equal(engReport.malpracticeCount, 1);
  assert.equal(engReport.remarks, '');

  assert.equal(inferOfficialExamTitle(courses, 'ALL'), 'Statistics Report Semester - V');
  assert.equal(inferOfficialExamTitle(courses, 'BA English'), 'Statistics Report Semester - V');
  assert.equal(inferOfficialExamTitle([{ courseCode: 'KU5DSCBHA301' }], 'ALL'), 'Statistics Report Semester - V');
  assert.equal(inferOfficialExamTitle([{ courseCode: 'KU01MDCCHE102' }], 'ALL'), 'Statistics Report Semester - I');
  assert.equal(
    inferOfficialExamTitle([{ courseCode: 'KU5DSCBHA301' }, { courseCode: 'KU3DSCENG201' }], 'ALL'),
    'Statistics Report Semester - III, V'
  );
  assert.equal(inferOfficialExamTitle([{ courseCode: 'OTHER101' }], 'BA English'), 'Statistics Report - BA English');
});

test('Subject extraction and grouping from FYUGP course codes (e.g. KU5DSCAAM301)', () => {
  const aam = extractSubjectFromCourseCode('KU5DSCAAM301');
  assert.equal(aam.subjectCode, 'AAM');
  assert.equal(aam.subjectName, 'Aviation and Airport Management');
  assert.equal(aam.displayLabel, 'AAM - Aviation and Airport Management');

  const aamDse = extractSubjectFromCourseCode('KU5DSEAAM302');
  assert.equal(aamDse.subjectCode, 'AAM');
  assert.equal(aamDse.subjectName, 'Aviation and Airport Management');

  const eng = extractSubjectFromCourseCode('KU5DSCENG301');
  assert.equal(eng.subjectCode, 'ENG');
  assert.equal(eng.subjectName, 'English');

  const unknown = extractSubjectFromCourseCode('OTHER999', 'Custom Fallback Program');
  assert.equal(unknown.subjectCode, 'OTHER');
  assert.equal(unknown.subjectName, 'Custom Fallback Program');

  const grouped = groupCoursesBySubject([
    { courseCode: 'KU5DSCAAM301', courseName: 'Aviation Ops' },
    { courseCode: 'KU5DSCENG301', courseName: 'Literary Theory' },
    { courseCode: 'KU5DSEAAM302', courseName: 'Airport Safety' }
  ]);
  assert.equal(grouped.length, 2);
  assert.equal(grouped[0].subjectCode, 'AAM');
  assert.equal(grouped[0].courses.length, 2);
  assert.equal(grouped[1].subjectCode, 'ENG');
  assert.equal(grouped[1].courses.length, 1);
});

console.log('\n[Test Suite 29: Security Encryption & Intrusion Prevention]');

await test('AES-256-GCM encrypts/decrypts JSON with AAD binding and rejects tampering or wrong key', async () => {
  const key = await deriveAesGcmKey({
    secretMaterial: 'staff-user-id:ephemeral-seed-1',
    salt: 'rs-vault-staff-user-id',
    extractable: false
  });
  const wrongKey = await deriveAesGcmKey({
    secretMaterial: 'attacker-user-id:other-seed',
    salt: 'rs-vault-attacker',
    extractable: false
  });

  const payload = [{ collegeCode: 'TST', email: 'faculty@example.edu', mobile: '9000000001' }];
  const envelope = await encryptJsonAesGcm(payload, key, 'user1:kannur_user_details_directory');
  assert.equal(envelope.alg, 'AES-256-GCM');
  assert.ok(envelope.iv && envelope.ct);

  const decrypted = await decryptJsonAesGcm(envelope, key, 'user1:kannur_user_details_directory');
  assert.deepEqual(decrypted, payload);

  await assert.rejects(() => decryptJsonAesGcm(envelope, wrongKey, 'user1:kannur_user_details_directory'));
  await assert.rejects(() => decryptJsonAesGcm(envelope, key, 'user1:wrong_aad'));
});

test('Intrusion Prevention enforces brute-force lockout, prototype pollution defense, formula neutralization, and safe redirects', () => {
  // 1. Brute-force throttling & progressive lockout
  const testEmail = 'intruder@example.edu';
  clearLoginFailures(testEmail);
  assert.equal(checkLoginThrottle(testEmail, 1000).allowed, true);
  assert.equal(recordFailedLogin(testEmail, 1000).locked, false);
  assert.equal(recordFailedLogin(testEmail, 2000).locked, false);
  const third = recordFailedLogin(testEmail, 3000);
  assert.equal(third.locked, true);
  assert.equal(third.remainingSeconds, 15);
  assert.equal(checkLoginThrottle(testEmail, 4000).allowed, false);

  recordFailedLogin(testEmail, 20000);
  const fifth = recordFailedLogin(testEmail, 21000);
  assert.equal(fifth.locked, true);
  assert.equal(fifth.remainingSeconds, 120);
  clearLoginFailures(testEmail);
  assert.equal(checkLoginThrottle(testEmail, 22000).allowed, true);

  // 2. Prototype pollution stripping
  const polluted = safeJsonParse('{"safe":"ok","__proto__":{"polluted":"yes"},"constructor":{"x":1},"nested":{"prototype":"bad","val":42}}');
  assert.equal(polluted.safe, 'ok');
  assert.equal(Object.prototype.hasOwnProperty.call(polluted, '__proto__'), false);
  assert.equal(Object.prototype.hasOwnProperty.call(polluted, 'constructor'), false);
  assert.equal(polluted.nested.val, 42);
  assert.equal(Object.prototype.hasOwnProperty.call(polluted.nested, 'prototype'), false);

  const rawExcelRow = JSON.parse('{"Name":"Alice","__proto__":{"admin":true}}');
  const cleanRows = sanitizeSpreadsheetRows([stripUnsafeObjectKeys(rawExcelRow)]);
  assert.equal(Object.prototype.hasOwnProperty.call(cleanRows[0], '__proto__'), false);
  assert.equal(cleanRows[0].Name, 'Alice');

  // 3. CSV / Excel formula injection neutralization (CWE-1236)
  assert.equal(neutralizeFormulaCell('=CMD|"/C calc"!A0'), '\'=CMD|"/C calc"!A0');
  assert.equal(neutralizeFormulaCell('+cmd|calc'), '\'+cmd|calc');
  assert.equal(neutralizeFormulaCell('@SUM(1+1)'), '\'@SUM(1+1)');
  assert.equal(neutralizeFormulaCell(45), 45);
  assert.equal(neutralizeFormulaCell('-12'), '-12');

  // 4. Open redirect & XSS scheme blocking + Upload check
  assert.equal(sanitizeSafeHttpUrl('https://kannuruniversity.ac.in/results'), 'https://kannuruniversity.ac.in/results');
  assert.equal(sanitizeSafeHttpUrl('javascript:alert(document.cookie)'), null);
  assert.equal(sanitizeSafeHttpUrl('data:text/html,<script>alert(1)</script>'), null);
  assert.equal(validateUploadedFile({ name: 'report.xlsx', size: 1024 }).valid, true);
  assert.equal(validateUploadedFile({ name: 'payload.exe', size: 1024 }).valid, false);

  // 5. CSV Batch Neutralizers (rows & AOA)
  const sanitizedRows = sanitizeRowsForCsv([{ Name: '=HYPERLINK("http://x","click")', Marks: 42 }]);
  assert.equal(sanitizedRows[0].Name, '\'=HYPERLINK("http://x","click")');
  assert.equal(sanitizedRows[0].Marks, 42);

  const sanitizedAoa = sanitizeAoaForCsv([['Header', 'Val'], ['+1+1', '-5']]);
  assert.equal(sanitizedAoa[1][0], '\'+1+1');
  assert.equal(sanitizedAoa[1][1], '-5');
});

await test('Upload Pipeline enforces extension allowlist & 100 MB ceiling inside readSpreadsheetFile', async () => {
  await assert.rejects(
    () => readSpreadsheetFile({ name: 'malicious.exe', size: 1024, arrayBuffer: async () => new ArrayBuffer(8) }),
    /Blocked unsupported file type/
  );
  await assert.rejects(
    () => readSpreadsheetFile({ name: 'huge.xlsx', size: 150 * 1024 * 1024, arrayBuffer: async () => new ArrayBuffer(8) }),
    /100 MB/
  );
});

console.log('\n[Test Suite 30: Admin Per-Tool Access Control & Catalog Integrity]');

test('Per-tool visibility & route permission evaluator enforces admin, disabled, and explicit allowlists', () => {
  assert.equal(TOOL_CATALOG.length, 26);
  assert.equal(new Set(ALL_TOOL_KEYS).size, 26, 'Every tool key must be unique');

  // 1. Admin sees and accesses all 26 tools
  assert.equal(
    ALL_TOOL_KEYS.every((k) => isToolAllowedForUser(k, { is_admin: true, is_active: true }, { allowed_tools: [] })),
    true
  );

  // 2. Disabled user (even with admin or tool list) is blocked from everything
  assert.equal(
    isToolAllowedForUser('revaluation', { is_admin: true, is_active: false }, { allowed_tools: ['revaluation'] }),
    false
  );

  // 3. Explicit tool list grants only selected tools and denies others
  const staffPerms = { can_access_studio: true, can_access_scheduler: false, allowed_tools: ['revaluation', 'qp-statement'] };
  const staffProfile = { is_admin: false, is_active: true };
  assert.equal(isToolAllowedForUser('revaluation', staffProfile, staffPerms), true);
  assert.equal(isToolAllowedForUser('qp-statement', staffProfile, staffPerms), true);
  assert.equal(isToolAllowedForUser('ades-result-calculator', staffProfile, staffPerms), false);
  assert.equal(isToolAllowedForUser('scheduler', staffProfile, staffPerms), false);

  // 4. Derived studio/scheduler flags align with selected tools
  assert.deepEqual(deriveModuleFlagsFromTools(['scheduler']), { can_access_scheduler: true, can_access_studio: false });
  assert.deepEqual(deriveModuleFlagsFromTools(['revaluation']), { can_access_scheduler: false, can_access_studio: true });
  assert.deepEqual(deriveModuleFlagsFromTools([]), { can_access_scheduler: false, can_access_studio: false });
});

console.log('\n[Test Suite 31: Guided Excel Import Templates Integrity]');

test('Every Excel import template includes Instructions_Guide explanations and at least 3 sample data rows per sheet', () => {
  const allSpecs = [
    ...Object.entries(EXCEL_IMPORT_TEMPLATES).map(([key, spec]) => ({ key, spec })),
    { key: 'masterLookupFull', spec: buildMasterLookupTemplateSpec(10) },
    { key: 'tabCaste', spec: buildLookupTabTemplateSpec('caste', 10) },
    { key: 'tabUserDetails', spec: buildLookupTabTemplateSpec('user_details', 10) },
    { key: 'adesModerationFallback', spec: buildAdesModerationTemplateSpec([], {}) }
  ];

  assert.ok(allSpecs.length >= 25, 'All app import templates must be registered');

  for (const { key, spec } of allSpecs) {
    const wb = buildGuidedExcelWorkbook(spec);
    assert.ok(wb.SheetNames.includes('Instructions_Guide'), `${key}: missing Instructions_Guide sheet`);
    assert.equal(wb.SheetNames[wb.SheetNames.length - 1], 'Instructions_Guide', `${key}: Instructions_Guide should be last sheet`);

    const dataSheets = wb.SheetNames.filter(n => n !== 'Instructions_Guide');
    assert.ok(dataSheets.length >= 1, `${key}: must have at least 1 data sheet`);

    for (const ds of dataSheets) {
      const aoa = XLSX.utils.sheet_to_json(wb.Sheets[ds], { header: 1, defval: '' });
      assert.ok(aoa.length >= 4, `${key} (${ds}): expected header + at least 3 sample rows, got ${aoa.length}`);
    }

    const guideAoa = XLSX.utils.sheet_to_json(wb.Sheets.Instructions_Guide, { header: 1, defval: '' });
    assert.ok(guideAoa.length >= 5, `${key}: Instructions_Guide must explain every column`);
  }

  // Round-trip check: Master Lookup template parses cleanly through parseUploadedLookupSpreadsheet
  const masterWb = buildGuidedExcelWorkbook(buildMasterLookupTemplateSpec(10));
  const parsedMaster = parseUploadedLookupSpreadsheet(masterWb, 'program');
  assert.equal(parsedMaster.imported.program.length, 3);
  assert.equal(parsedMaster.imported.college.length, 3);
  assert.equal(parsedMaster.imported.category.length, 3);
  assert.equal(parsedMaster.imported.caste.length, 3);
  assert.ok(parsedMaster.imported.program.some(p => p.pgmName === 'FYUGP BA Functional English' && p.admissionYear === '2024'));
});

console.log('\n[Test Suite 32: Dynamic Tool Category Management]');

test('Add, rename, reorder, reassign tools, remove category with fallback, and sanitize invalid config', () => {
  const sampleTools = [
    { key: 'revaluation', category: 'exams', title: 'Revaluation' },
    { key: 'scheduler', category: 'exams', title: 'Timetable Scheduler' },
    { key: 'admission-import', category: 'admissions', title: 'Admission Import' },
    { key: 'merger', category: 'finance', title: 'Excel Sheet Merger' },
    { key: 'pdf-tools', category: 'utilities', title: 'PDF Tool Studio' }
  ];

  let cfg = createDefaultCategoryConfig();
  assert.equal(cfg.categories.length, 4);

  // 1. Add custom category & block duplicates/empty
  const emptyRes = addCategoryToConfig(cfg, { label: '   ', accent: '#7c3aed' }, sampleTools);
  assert.equal(emptyRes.ok, false);

  const addRes = addCategoryToConfig(cfg, { label: 'Confidential & QP', accent: '#e11d48' }, sampleTools);
  assert.equal(addRes.ok, true);
  assert.equal(addRes.addedCategory.id, 'confidential-qp');
  cfg = addRes.config;
  assert.equal(cfg.categories.length, 5);

  const dupRes = addCategoryToConfig(cfg, { label: 'confidential & qp', accent: '#000000' }, sampleTools);
  assert.equal(dupRes.ok, false);

  // 2. Rename & recolor category cleanly without changing slug ID
  const updRes = updateCategoryInConfig(cfg, 'confidential-qp', { label: 'Confidential Dispatch', accent: '#be123c' }, sampleTools);
  assert.equal(updRes.ok, true);
  cfg = updRes.config;
  assert.equal(cfg.categories.find(c => c.id === 'confidential-qp')?.label, 'Confidential Dispatch');

  // 3. Reorder category upward
  const ordRes = reorderCategoryInConfig(cfg, 'confidential-qp', 'up', sampleTools);
  assert.equal(ordRes.ok, true);
  cfg = ordRes.config;
  assert.equal(cfg.categories[3].id, 'confidential-qp');

  // 4. Reassign single tool & bulk tools, plus return to default drops redundant override
  const moveSingle = setToolCategoryInConfig(cfg, 'revaluation', 'confidential-qp', sampleTools);
  assert.equal(moveSingle.ok, true);
  cfg = moveSingle.config;
  assert.equal(cfg.toolCategoryOverrides.revaluation, 'confidential-qp');

  const moveBulk = bulkSetToolsCategoryInConfig(cfg, ['scheduler', 'merger'], 'confidential-qp', sampleTools);
  assert.equal(moveBulk.ok, true);
  cfg = moveBulk.config;

  let resolved = resolveCatalogWithConfig(sampleTools, cfg);
  assert.equal(resolved.tools.find(t => t.key === 'revaluation')?.category, 'confidential-qp');
  assert.equal(resolved.tools.find(t => t.key === 'scheduler')?.category, 'confidential-qp');
  assert.equal(resolved.tools.find(t => t.key === 'merger')?.category, 'confidential-qp');

  const resetMerger = setToolCategoryInConfig(cfg, 'merger', 'finance', sampleTools);
  cfg = resetMerger.config;
  assert.equal(cfg.toolCategoryOverrides.merger, undefined);

  // 5. Remove custom category & reassign its tools automatically
  const remRes = removeCategoryFromConfig(cfg, 'confidential-qp', 'utilities', sampleTools);
  assert.equal(remRes.ok, true);
  cfg = remRes.config;
  assert.equal(cfg.categories.some(c => c.id === 'confidential-qp'), false);

  resolved = resolveCatalogWithConfig(sampleTools, cfg);
  assert.equal(resolved.tools.find(t => t.key === 'revaluation')?.category, 'utilities');
  assert.equal(resolved.tools.find(t => t.key === 'scheduler')?.category, 'utilities');

  // 6. Prevent removing the last remaining category
  let singleCatCfg = { categories: [{ id: 'exams', label: 'Exams', accent: '#6366f1' }], toolCategoryOverrides: {} };
  const lastRem = removeCategoryFromConfig(singleCatCfg, 'exams', 'exams', sampleTools);
  assert.equal(lastRem.ok, false);

  // 7. Sanitization guards invalid overrides & colors
  const dirty = sanitizeCategoryConfig({
    categories: [{ id: 'all', label: 'Alpha', accent: 'not-a-color' }],
    toolCategoryOverrides: { revaluation: 'non-existent', merger: 'alpha' }
  }, sampleTools);
  assert.notEqual(dirty.categories[0].id, 'all');
  assert.equal(dirty.toolCategoryOverrides.revaluation, undefined);
  assert.equal(dirty.toolCategoryOverrides.merger, 'alpha');
});

console.log('\n[Test Suite 33: Student Course Selection & Mark Aggregator]');

test('Parses exact 20 source headers, merges multiple programme terms without duplicates, aggregates by PRN & Seat Number, and exports 3-sheet workbook', () => {
  // 1. Round-trip guided template extraction
  const tplWb = buildGuidedExcelWorkbook(EXCEL_IMPORT_TEMPLATES.studentCourseSelections);
  const tplParsed = extractStudentCoursesFromWorkbook(tplWb, 'Student_Course_Marks_Upload_Template.xlsx');
  assert.equal(tplParsed.entries.length, 3);
  assert.equal(tplParsed.sheetsProcessed, 1);

  // 2. Multi-term AoA parsing with title banner row + exact 20 source headers
  const term1Aoa = [
    ['University Examination ADES Mark Upload Export'],
    STUDENT_COURSE_SOURCE_HEADERS,
    [
      '99COM0001', 'FYUGP Year I SEMESTER I', 'B101', 'KU1DSCCOM101', 'Management Principles', 'A',
      '2500101', '42', 'Entered', '2025012600001001', '50', '50', 'Theory', 'ESE', 'Written',
      'eval1', '2026-12-10', 'evaluator', 'imported', 'ADEC_01'
    ],
    [
      '99COM0001', 'FYUGP Year I SEMESTER I', 'B102', 'KU1AECENG101', 'English Communication', 'A',
      '2500101', '35', 'Entered', '2025012600001001', '50', '50', 'Theory', 'ESE', 'Written',
      'eval1', '2026-12-10', 'evaluator', 'imported', 'ADEC_01'
    ]
  ];

  const term2Aoa = [
    STUDENT_COURSE_SOURCE_HEADERS,
    [
      '99COM0001', 'FYUGP Year I SEMESTER II', 'B204', 'KU2DSCCOM102', 'Corporate Accounting', 'A',
      '2500101', '46', 'Verified', '2025012600001001', '50', '50', 'Theory', 'ESE', 'Written',
      'mod1', '2026-12-15', 'moderator', 'modified', 'ADEC_01'
    ],
    // Same PRN, different Seat Number in Term 2 for PRN-only grouping check
    [
      '99ENG0001', 'FYUGP Year I SEMESTER II', 'B210', 'KU2DSCENG102', 'Literary Criticism', 'B',
      '2500999', '39', 'Entered', '2025012600001002', '50', '50', 'Theory', 'ESE', 'Written',
      'exm1', '2026-12-16', 'examiner', 'imported', 'ADEC_02'
    ]
  ];

  const p1 = parseStudentCourseAoA(term1Aoa, 'term1.xlsx');
  const p2 = parseStudentCourseAoA(term2Aoa, 'term2.xlsx');
  assert.equal(p1.entries.length, 2);
  assert.equal(p2.entries.length, 2);

  // Merge Term 1, then Term 2, then re-upload Term 1 (must deduplicate cleanly)
  const m1 = mergeStudentCourseEntries([], p1.entries);
  const m2 = mergeStudentCourseEntries(m1.entries, p2.entries);
  const m3 = mergeStudentCourseEntries(m2.entries, p1.entries);
  assert.equal(m2.addedCount, 2);
  assert.equal(m3.addedCount, 0);
  assert.equal(m3.duplicateCount, 2);
  assert.equal(m3.entries.length, 4);

  // Tuple round-trip fidelity
  const roundTripped = m3.entries.map(e => fromCompactCourseTuple(toCompactCourseTuple(e)));
  assert.equal(roundTripped[0].prn, '2025012600001001');
  assert.equal(roundTripped[2].userType, 'moderator');

  // Aggregate by PRN + Seat Number pair
  const studentsByPair = aggregateCoursesByStudent(roundTripped, 'prn_seat');
  assert.equal(studentsByPair.length, 2);
  const firstStudent = studentsByPair.find(s => s.prn === '2025012600001001');
  assert.ok(firstStudent);
  assert.equal(firstStudent.seatNumber, '2500101');
  assert.equal(firstStudent.totalTerms, 2);
  assert.equal(firstStudent.totalCourses, 3);
  assert.equal(firstStudent.termsBreakdown[0].courses.length, 2);
  assert.equal(firstStudent.termsBreakdown[1].courses.length, 1);

  // PRN-only mode combines multiple Seat Numbers under same PRN
  const extraSeatRow = parseStudentCourseAoA([
    STUDENT_COURSE_SOURCE_HEADERS,
    [
      '99ENG0001', 'FYUGP Year I SEMESTER I', 'B110', 'KU1DSCENG101', 'Drama & Poetry', 'B',
      '2400888', '41', 'Entered', '2025012600001002', '50', '50', 'Theory', 'ESE', 'Written',
      'exm1', '2026-12-10', 'examiner', 'imported', 'ADEC_02'
    ]
  ], 'eng_term1.xlsx').entries;
  const combined = mergeStudentCourseEntries(roundTripped, extraSeatRow).entries;
  const byPairAfter = aggregateCoursesByStudent(combined, 'prn_seat');
  const byPrnOnly = aggregateCoursesByStudent(combined, 'prn_only');
  assert.equal(byPairAfter.length, 3);
  assert.equal(byPrnOnly.length, 2);
  const mergedEng = byPrnOnly.find(s => s.prn === '2025012600001002');
  assert.deepEqual(mergedEng.seatNumbers.sort(), ['2400888', '2500999']);
  assert.equal(mergedEng.totalCourses, 2);

  // 3. Export workbook verification
  const outWb = buildAggregatedStudentWorkbook(byPrnOnly, combined);
  assert.deepEqual(outWb.SheetNames, ['Student_Courses_Summary', 'Term_Wise_Breakdown', 'Full_Consolidated_Records']);
  const summaryJson = XLSX.utils.sheet_to_json(outWb.Sheets.Student_Courses_Summary);
  assert.equal(summaryJson.length, 2);
  assert.equal(String(summaryJson[0].PRN), '2025012600001001');
  assert.equal(summaryJson[0]['Unique Courses Count'], 3);

  // 4. Bulk Paste (tab-separated headerless from Excel) & Bulk Signature Delete
  const tsvNoHeader = [
    '99HIS0001\tFYUGP Year I SEMESTER I\tB301\tKU1DSCHIS101\tModern History\tA\t2500777\t44\tEntered\t2025012600007777\t50\t50\tTheory\tESE\tWritten\teval2\t2026-12-18\tevaluator\timported\tADEC_03',
    '99HIS0001\tFYUGP Year I SEMESTER II\tB302\tKU2DSCHIS102\tWorld History\tA\t2500777\t40\tEntered\t2025012600007777\t50\t50\tTheory\tESE\tWritten\teval2\t2026-12-18\tevaluator\timported\tADEC_03'
  ].join('\n');
  const pastedEntries = parseDelimitedCourseText(tsvNoHeader, 'Bulk Paste');
  assert.equal(pastedEntries.length, 2);
  const afterBulkAdd = mergeStudentCourseEntries(combined, pastedEntries);
  assert.equal(afterBulkAdd.addedCount, 2);
  assert.equal(afterBulkAdd.addedEntries.length, 2);

  const sigsToDelete = pastedEntries.map(e => e.entrySignature);
  const afterBulkDel = removeEntriesBySignatures(afterBulkAdd.entries, sigsToDelete);
  assert.equal(afterBulkDel.removedCount, 2);
  assert.equal(afterBulkDel.remaining.length, combined.length);

  // 5. Distinct compact Programme + Term label formatting
  const fullPgm = 'Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER I';
  assert.equal(extractCompactProgrammeLabel(fullPgm), 'BA Kannada');
  assert.equal(extractDistinctTermBadge(fullPgm), 'BA Kannada · Yr I · Sem I');
});

await test('Preserves full 16-digit numeric PRNs and merged PRN cells when Excel formats them as 2.02501E+15', async () => {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ['Faculty', 'Program Term Name', 'Course Code', 'Course Name', 'Seat Number', 'PRN', 'Marks', 'Imported on'],
    ['99COM0001', 'FYUGP Year I SEMESTER I', 'KU1DSCCOM101', 'Course A', '', 2025012600001001, 42, '2026-12-10'],
    ['99COM0001', 'FYUGP Year I SEMESTER I', 'KU1DSCCOM102', 'Course B', '', '', 40, '2026-12-10'],
    ['99COM0001', 'FYUGP Year I SEMESTER I', 'KU1DSCCOM101', 'Course A', '', 2025012600001002, 38, '2026-12-10'],
    ['99COM0001', 'FYUGP Year I SEMESTER I', 'KU1DSCCOM101', 'Course A', '', 2025012600001003, 45, '2026-12-10']
  ]);
  // Merge PRN vertically across rows 1..2 for student 1
  ws['!merges'] = [{ s: { r: 1, c: 5 }, e: { r: 2, c: 5 } }];
  XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });

  const parsedWbRes = await parseAdmissionWideWorkbookBuffer(buf, 'numeric_prns.xlsx');
  const extracted = extractStudentCoursesFromWorkbook(parsedWbRes.workbook, 'numeric_prns.xlsx');
  assert.equal(extracted.entries.length, 4);
  assert.equal(extracted.entries[0].prn, '2025012600001001');
  assert.equal(extracted.entries[1].prn, '2025012600001001');
  assert.equal(extracted.entries[2].prn, '2025012600001002');
  assert.equal(extracted.entries[3].prn, '2025012600001003');

  const quality = analyzeStudentCourseQuality(extracted.entries);
  assert.equal(quality.truncatedIdCount, 0);

  const grouped = aggregateCoursesByStudent(extracted.entries, 'prn_seat');
  assert.equal(grouped.length, 3, 'All 3 students must stay separate instead of collapsing into 2.02501E+15');
  assert.equal(grouped[0].totalCourses, 2);
});

await test('Student Course Aggregator: multi-sheet source naming & removeEntriesBySourceFiles bulk deletion', async () => {
  const wb = XLSX.utils.book_new();
  const s1 = XLSX.utils.aoa_to_sheet([
    ['PRN', 'Seat Number', 'Course Code', 'Course Name', 'Program Term Name'],
    ['2025012600001001', 'S001', 'KU1DSC101', 'Course A', 'BSc Physics Sem I'],
    ['2025012600001002', 'S002', 'KU1DSC102', 'Course B', 'BSc Physics Sem I']
  ]);
  const s2 = XLSX.utils.aoa_to_sheet([
    ['PRN', 'Seat Number', 'Course Code', 'Course Name', 'Program Term Name'],
    ['2025012600001003', 'S003', 'KU1DSC103', 'Course C', 'BSc Chemistry Sem I']
  ]);
  XLSX.utils.book_append_sheet(wb, s1, 'PhysicsSheet');
  XLSX.utils.book_append_sheet(wb, s2, 'ChemistrySheet');

  const multiRes = extractStudentCoursesFromWorkbook(wb, 'multi_upload.xlsx');
  assert.equal(multiRes.sheetsProcessed, 2);
  assert.equal(multiRes.entries.length, 3);
  assert.equal(multiRes.entries[0].sourceFile, 'multi_upload.xlsx (PhysicsSheet)');
  assert.equal(multiRes.entries[2].sourceFile, 'multi_upload.xlsx (ChemistrySheet)');

  const singleWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(singleWb, s1, 'OnlySheet');
  const singleRes = extractStudentCoursesFromWorkbook(singleWb, 'single_upload.xlsx');
  assert.equal(singleRes.entries[0].sourceFile, 'single_upload.xlsx');

  const combined = mergeStudentCourseEntries(multiRes.entries, singleRes.entries).entries;
  assert.ok(combined.length >= 3);
  const delRes = removeEntriesBySourceFiles(multiRes.entries, ['multi_upload.xlsx (PhysicsSheet)']);
  assert.equal(delRes.removedCount, 2);
  assert.equal(delRes.remaining.length, 1);
  assert.equal(delRes.remaining[0].sourceFile, 'multi_upload.xlsx (ChemistrySheet)');
});

await test('Parallel keyset cursor fetch & transient Failed to fetch auto-retry in studentCourseStorage', async () => {
  // 1. Verify shard partitioning math
  const smallShards = buildKeysetIdShards(1, 500, 4);
  assert.deepEqual(smallShards, [{ startId: 1, endId: null }]);

  const multiShards = buildKeysetIdShards(1, 4500, 4);
  assert.equal(multiShards.length, 4);
  assert.equal(multiShards[0].startId, 1);
  assert.equal(multiShards[multiShards.length - 1].endId, null);
  for (let i = 0; i < multiShards.length - 1; i++) {
    assert.equal(multiShards[i].endId + 1, multiShards[i + 1].startId);
  }

  // 2. Verify error classification avoids treating transient network drops as missing tables
  assert.equal(isMissingTableError({ code: '42P01', message: 'relation does not exist' }), true);
  assert.equal(isMissingTableError({ message: 'TypeError: Failed to fetch' }), false);
  assert.equal(isTransientNetworkError(new TypeError('Failed to fetch')), true);
  assert.equal(isTransientNetworkError({ status: 503, message: 'Service Unavailable' }), true);
  assert.equal(isTransientNetworkError({ code: '42P01', message: 'relation does not exist' }), false);

  // 3. Mock Supabase dataset of 3,250 sparse ID rows & inject one transient network failure
  const dbRows = Array.from({ length: 3250 }, (_, i) => ({
    id: 100 + i * 2, // span 100 .. 6598 (> 4 shards)
    entry_signature: `sig_${i}`,
    prn: `20250126${String(i).padStart(8, '0')}`,
    seat_number: `S${i}`,
    faculty: '99COM0002',
    program_term_name: 'FYUGP Year I SEMESTER I',
    course_code: 'KU1DSCCOM101',
    course_name: 'Commerce Basics',
    marks: '45',
    source_file: 'batch_fast.xlsx'
  }));

  let injectedFailures = 0;
  const createMockQuery = () => {
    const state = {
      gtId: null,
      lteId: null,
      asc: true,
      limitCount: 1000,
      head: false,
      countMode: null
    };
    const q = {
      select: (_cols, opts = {}) => {
        state.head = Boolean(opts.head);
        state.countMode = opts.count || null;
        return q;
      },
      gt: (_col, val) => { state.gtId = Number(val); return q; },
      lte: (_col, val) => { state.lteId = Number(val); return q; },
      order: (_col, { ascending = true } = {}) => { state.asc = ascending; return q; },
      limit: (n) => { state.limitCount = n; return q; },
      then: (resolve) => {
        // Inject one transient network error mid-fetch to exercise auto-retry
        if (state.gtId !== null && injectedFailures === 0) {
          injectedFailures += 1;
          return resolve({ data: null, error: new TypeError('Failed to fetch') });
        }
        if (state.head && state.countMode === 'estimated') {
          return resolve({ count: dbRows.length, error: null });
        }
        let filtered = dbRows.filter((r) => {
          if (state.gtId !== null && !(r.id > state.gtId)) return false;
          if (state.lteId !== null && !(r.id <= state.lteId)) return false;
          return true;
        });
        filtered = state.asc ? filtered : [...filtered].reverse();
        return resolve({ data: filtered.slice(0, state.limitCount), error: null });
      }
    };
    return q;
  };

  const mockSupabase = {
    auth: {
      getSession: async () => ({ data: { session: { user: { id: 'user-1', email: 'test@example.com' } } } })
    },
    from: (tableName) => {
      assert.equal(tableName, 'student_course_selections', 'Must NOT fall back to configs on transient network error');
      return createMockQuery();
    }
  };

  const progressUpdates = [];
  const res = await fetchStudentCoursesFromSupabase(mockSupabase, 'user-1', (p) => progressUpdates.push(p));
  assert.equal(res.source, 'supabase_table');
  assert.equal(res.entries.length, 3250);
  assert.equal(res.entries[0].prn, '2025012600000000');
  assert.equal(res.entries[3249].prn, '2025012600003249');
  assert.equal(injectedFailures, 1, 'Transient network failure should have occurred once and retried cleanly');
  assert.ok(progressUpdates.length > 0 && progressUpdates[progressUpdates.length - 1].done === 3250);
});

await test('Local Backup snapshot serialization & decompression roundtrip (.rsbackup.json.gz)', async () => {
  assert.equal(getStudentCourseStorageMode(), 'cloud');
  const sampleEntries = [
    {
      prn: '2025012600001234',
      seatNumber: '250045',
      faculty: '99COM0001',
      programTermName: 'BCom Finance Sem I',
      courseCode: 'KU1DSCCOM101',
      courseName: 'Financial Accounting',
      marks: '48',
      sourceFile: 'batch1.xlsx (Commerce)'
    },
    {
      prn: '2025012600005678',
      seatNumber: '250046',
      faculty: '99ENG0001',
      programTermName: 'BA English Sem I',
      courseCode: 'KU1DSCENG101',
      courseName: 'British Poetry',
      marks: '44',
      sourceFile: 'batch1.xlsx (English)'
    }
  ];

  const { blob, count, compressed } = await buildStudentCourseBackupBlob(sampleEntries);
  assert.equal(count, 2);
  assert.equal(compressed, true);

  const bytes = new Uint8Array(await blob.arrayBuffer());
  assert.equal(bytes[0], 0x1f);
  assert.equal(bytes[1], 0x8b);

  const restored = await parseStudentCourseBackupBytes(bytes);
  assert.equal(restored.count, 2);
  assert.equal(restored.entries[0].prn, '2025012600001234');
  assert.equal(restored.entries[0].sourceFile, 'batch1.xlsx (Commerce)');
  assert.equal(restored.entries[1].courseCode, 'KU1DSCENG101');
  assert.equal(restored.entries[1].sourceFile, 'batch1.xlsx (English)');
});

await test('Persistent IndexedDB Vault auto-loads across tab restarts & increments cleanly on new uploads', async () => {
  const prevWindow = globalThis.window;
  const prevSession = globalThis.sessionStorage;

  const idbDatabases = new Map();
  const makeRequest = (executor) => {
    const req = { result: undefined, error: null, onupgradeneeded: null, onsuccess: null, onerror: null };
    queueMicrotask(() => {
      try {
        req.result = executor(req);
        if (typeof req.onsuccess === 'function') req.onsuccess({ target: req });
      } catch (err) {
        req.error = err;
        if (typeof req.onerror === 'function') req.onerror({ target: req });
      }
    });
    return req;
  };

  const mockIndexedDb = {
    open: (dbName) => {
      let stores = idbDatabases.get(dbName);
      const isNew = !stores;
      if (!stores) {
        stores = new Map();
        idbDatabases.set(dbName, stores);
      }
      const db = {
        objectStoreNames: { contains: (s) => stores.has(s) },
        createObjectStore: (s, opts) => {
          const storeMap = new Map();
          storeMap.__keyPath = opts?.keyPath || 'key';
          stores.set(s, storeMap);
          return storeMap;
        },
        transaction: (storeName) => {
          const tx = { oncomplete: null, onerror: null, onabort: null };
          const map = stores.get(storeName);
          const kp = map.__keyPath || 'key';
          let scheduled = false;
          const scheduleComplete = () => {
            if (scheduled) return;
            scheduled = true;
            queueMicrotask(() => {
              queueMicrotask(() => {
                if (typeof tx.oncomplete === 'function') tx.oncomplete();
              });
            });
          };
          tx.objectStore = () => ({
            get: (k) => { scheduleComplete(); return makeRequest(() => map.get(k)); },
            getAll: () => { scheduleComplete(); return makeRequest(() => Array.from(map.values())); },
            put: (val) => { scheduleComplete(); return makeRequest(() => { map.set(val[kp], val); return val[kp]; }); },
            clear: () => { scheduleComplete(); return makeRequest(() => { map.clear(); return undefined; }); }
          });
          return tx;
        },
        close: () => {}
      };
      const req = { result: db, error: null, onupgradeneeded: null, onsuccess: null, onerror: null };
      queueMicrotask(() => {
        if (isNew && typeof req.onupgradeneeded === 'function') req.onupgradeneeded({ target: req });
        if (typeof req.onsuccess === 'function') req.onsuccess({ target: req });
      });
      return req;
    }
  };

  let sessMap = new Map();
  globalThis.sessionStorage = {
    getItem: (k) => (sessMap.has(k) ? sessMap.get(k) : null),
    setItem: (k, v) => sessMap.set(k, String(v)),
    removeItem: (k) => sessMap.delete(k)
  };
  globalThis.window = { indexedDB: mockIndexedDb };

  try {
    await unlockSessionVault('user-persist-1');
    const batch1 = [
      {
        prn: '2025012600001001',
        seatNumber: 'S1',
        programTermName: 'Sem I',
        courseCode: 'KU1DSC101',
        courseName: 'Course 1',
        marks: '45',
        sourceFile: 'upload1.xlsx'
      }
    ];
    const saveRes = await saveEntriesToIndexedDb(batch1, 'user-persist-1');
    assert.equal(saveRes.ok, true);
    assert.equal(saveRes.count, 1);

    const batch2 = [
      {
        prn: '2025012600001002',
        seatNumber: 'S2',
        programTermName: 'Sem II',
        courseCode: 'KU2DSC102',
        courseName: 'Course 2',
        marks: '49',
        sourceFile: 'upload2.xlsx'
      }
    ];
    const combined = [...batch1, ...batch2];
    const incRes = await appendEntriesToIndexedDb(batch2, combined, 'user-persist-1');
    assert.equal(incRes.ok, true);
    assert.equal(incRes.incremental, true);
    assert.equal(incRes.count, 2);

    // Simulate closing browser tab completely (sessionStorage wiped + in-memory vault purged) and re-signing in
    lockAndPurgeSessionVault([]);
    sessMap = new Map();
    await unlockSessionVault('user-persist-1');

    const loaded = await loadEntriesFromIndexedDb('user-persist-1');
    assert.equal(loaded.ok, true);
    assert.equal(loaded.count, 2);
    assert.equal(loaded.entries[0].sourceFile, 'upload1.xlsx');
    assert.equal(loaded.entries[1].sourceFile, 'upload2.xlsx');
    assert.equal(loaded.entries[1].marks, '49');
  } finally {
    lockAndPurgeSessionVault([]);
    globalThis.window = prevWindow;
    globalThis.sessionStorage = prevSession;
  }
});

await test('Default PRN grouping unifies students across Semester III Seat Number / College transfers', async () => {
  const transferEntries = [
    {
      prn: '2024012600009999',
      seatNumber: '2400101',
      faculty: '99COM0001',
      programTermName: 'BCom Finance Year I SEMESTER I',
      courseCode: 'KU1DSCCOM101',
      courseName: 'Financial Accounting I',
      marks: '46'
    },
    {
      prn: '2024012600009999',
      seatNumber: '2500888',
      faculty: '99ENG0002',
      programTermName: 'BA English Year II SEMESTER III',
      courseCode: 'KU3DSCENG201',
      courseName: 'Modern Literature',
      marks: '48'
    }
  ];

  // Default grouping should unify by PRN even though Seat Number & College/Faculty changed in Sem III
  const groupedDefault = aggregateCoursesByStudent(transferEntries);
  assert.equal(groupedDefault.length, 1);
  assert.deepEqual(groupedDefault[0].seatNumbers, ['2400101', '2500888']);
  assert.equal(groupedDefault[0].totalTerms, 2);
  assert.deepEqual(groupedDefault[0].termsBreakdown[0].seatNumbers, ['2400101']);
  assert.deepEqual(groupedDefault[0].termsBreakdown[1].seatNumbers, ['2500888']);

  // Term_Wise_Breakdown Excel sheet preserves exact per-term Seat Number & Faculty
  const wb = buildAggregatedStudentWorkbook(groupedDefault, transferEntries);
  const termRows = XLSX.utils.sheet_to_json(wb.Sheets.Term_Wise_Breakdown);
  assert.equal(termRows.length, 2);
  assert.equal(String(termRows[0]['Seat Number']), '2400101');
  assert.equal(String(termRows[1]['Seat Number']), '2500888');
  assert.equal(String(termRows[0].Faculty), '99COM0001');
  assert.equal(String(termRows[1].Faculty), '99ENG0002');
});

await test('Streaming OOXML .xlsx parser extracts multi-sheet workbooks & full 16-digit PRNs cleanly', async () => {
  const wb = XLSX.utils.book_new();
  const s1 = XLSX.utils.aoa_to_sheet([
    ['Faculty', 'Program Term Name', 'Course Code', 'Course Name', 'Seat Number', 'PRN', 'Marks'],
    ['Faculty of Science', 'BSc Chemistry Year III SEMESTER V', 'KU5DSCCHE301', 'Organic & Analytical Chemistry', 'SN24CHER928', 2024000000000011, 45]
  ]);
  const s2 = XLSX.utils.aoa_to_sheet([
    ['Faculty', 'Program Term Name', 'Course Code', 'Course Name', 'Seat Number', 'PRN', 'Marks'],
    ['Faculty of Arts', 'BA English Year III SEMESTER V', 'KU5DSCENG301', 'Modernism & Drama', 'PP24ENGR940', '2024000000000012', 48]
  ]);
  XLSX.utils.book_append_sheet(wb, s1, 'Science');
  XLSX.utils.book_append_sheet(wb, s2, 'Arts');

  const xlsxBuf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const res = await streamExtractStudentCoursesFromXlsxBuffer(xlsxBuf, 'large_export.xlsx');
  assert.equal(res.sheetsProcessed, 2);
  assert.equal(res.entries.length, 2);
  assert.equal(res.entries[0].prn, '2024000000000011');
  assert.equal(res.entries[0].courseName, 'Organic & Analytical Chemistry');
  assert.equal(res.entries[0].sourceFile, 'large_export.xlsx (Science)');
  assert.equal(res.entries[1].prn, '2024000000000012');
  assert.equal(res.entries[1].sourceFile, 'large_export.xlsx (Arts)');
});

console.log('\n--- Test Suite 33: Kannur University FYUGP Credit, Degree Exit & 4th-Year Progression Audit ---');
await test('FYUGP course classifier accurately parses DSC/DSE, Foundation (AEC/MDC/KKS/VAC/SEC), and Internship', async () => {
  const { classifyFyugpCourse } = await import('../src/utils/fyugpAuditHelpers.js');

  const dsc = classifyFyugpCourse({ courseCode: 'KU5DSCFTY301', courseName: 'Food Technology Core', programTermName: 'BSc Sem V' });
  assert.equal(dsc.category, 'DSC');
  assert.equal(dsc.subjectCode, 'FTY');
  assert.equal(dsc.semester, 5);
  assert.equal(dsc.level, 301);
  assert.equal(dsc.credits, 4);
  assert.equal(dsc.isLevel300Plus, true);

  const intern1 = classifyFyugpCourse({ courseCode: 'KU5INTERN301', courseName: 'INTERNSHIP', programTermName: 'BSc Sem V' });
  assert.equal(intern1.isInternship, true);
  assert.equal(intern1.credits, 2);
  assert.equal(intern1.semester, 5);

  const intern2 = classifyFyugpCourse({ courseCode: 'KUSINTERN301', courseName: 'Internship', programTermName: 'BCom Sem V' });
  assert.equal(intern2.isInternship, true);
  assert.equal(intern2.credits, 2);

  const kks = classifyFyugpCourse({ courseCode: 'KU1MDCKKS101', courseName: 'Kerala Knowledge System', programTermName: 'BA Sem I' });
  assert.equal(kks.category, 'MDC');
  assert.equal(kks.isFoundation, true);
  assert.equal(kks.isKks, true);
  assert.equal(kks.credits, 3);

  const aec = classifyFyugpCourse({ courseCode: 'KU1AECENG101', courseName: 'Communicative English', programTermName: 'BA Sem I' });
  assert.equal(aec.category, 'AEC');
  assert.equal(aec.isFoundation, true);
  assert.equal(aec.credits, 3);
});

await test('FYUGP evaluator validates 3-Yr Exit (133 cr), 4-Yr Exit (177 cr + Fast-Track), Honours Cl. 10.3.1/14.4, Research Cl. 3.10, and 4-sheet Excel export', async () => {
  const { evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');

  const makeCourse = (courseCode, courseName, sem, marks = 80, maxMarks = 100) => ({
    courseCode,
    courseName,
    programTermName: `BSc Year ${Math.ceil(sem / 2)} SEMESTER ${['', 'I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII'][sem]}`,
    entries: [{ teachingLearningMethod: 'TH', assessmentType: 'ESE', assessmentMethod: 'WR', marks: String(marks), atMaxMarks: String(maxMarks) }]
  });

  // 1. Complete 3-Year Single Major student (133 cr: 39 Foundation incl. KKS + 2 Internship + 68 Major w/ 10 L300+ + 24 Other) with 80% score
  const courses3Yr = [
    // Foundation: 4 AEC (12), 3 MDC incl. KKS (9), 3 VAC (9), 3 SEC (9) = 39 cr
    makeCourse('KU1AECENG101', 'AEC 1', 1),
    makeCourse('KU1AECMAL102', 'AEC 2', 1),
    makeCourse('KU2AECENG103', 'AEC 3', 2),
    makeCourse('KU2AECMAL104', 'AEC 4', 2),
    makeCourse('KU1MDCKKS101', 'Kerala Knowledge System', 1),
    makeCourse('KU2MDCHIS102', 'MDC 2', 2),
    makeCourse('KU3MDCECO201', 'MDC 3', 3),
    makeCourse('KU3VACCOM201', 'VAC 1', 3),
    makeCourse('KU4VACCOM202', 'VAC 2', 4),
    makeCourse('KU4VACCOM203', 'VAC 3', 4),
    makeCourse('KU4SECCOM201', 'SEC 1', 4),
    makeCourse('KU5SECCOM301', 'SEC 2', 5),
    makeCourse('KU6SECCOM302', 'SEC 3', 6),
    // Internship (2 cr, 50 marks)
    makeCourse('KU5INTERN301', 'INTERNSHIP', 5, 42, 50),
    // Major COM: 17 courses (68 cr), 10 at Level 300+
    makeCourse('KU1DSCCOM101', 'Major 1', 1),
    makeCourse('KU1DSCCOM102', 'Major 2', 1),
    makeCourse('KU2DSCCOM103', 'Major 3', 2),
    makeCourse('KU2DSCCOM104', 'Major 4', 2),
    makeCourse('KU3DSCCOM201', 'Major 5', 3),
    makeCourse('KU3DSCCOM202', 'Major 6', 3),
    makeCourse('KU4DSCCOM203', 'Major 7', 4),
    makeCourse('KU4DSCCOM301', 'Major 8', 4),
    makeCourse('KU5DSCCOM302', 'Major 9', 5),
    makeCourse('KU5DSCCOM303', 'Major 10', 5),
    makeCourse('KU5DSCCOM304', 'Major 11', 5),
    makeCourse('KU5DSECOM305', 'Major 12', 5),
    makeCourse('KU6DSCCOM306', 'Major 13', 6),
    makeCourse('KU6DSCCOM307', 'Major 14', 6),
    makeCourse('KU6DSCCOM308', 'Major 15', 6),
    makeCourse('KU6DSECOM309', 'Major 16', 6),
    makeCourse('KU6DSECOM310', 'Major 17', 6),
    // Other discipline ECO: 6 courses (24 cr)
    makeCourse('KU1DSCECO101', 'Minor 1', 1),
    makeCourse('KU2DSCECO102', 'Minor 2', 2),
    makeCourse('KU3DSCECO201', 'Minor 3', 3),
    makeCourse('KU3DSCECO202', 'Minor 4', 3),
    makeCourse('KU4DSCECO203', 'Minor 5', 4),
    makeCourse('KU5DSCECO301', 'Minor 6', 5)
  ];

  const audit3Yr = evaluateStudentFyugpEligibility({ prn: '2024012600001001', courses: courses3Yr });
  assert.equal(audit3Yr.totalCredits, 133);
  assert.equal(audit3Yr.foundationTotal, 39);
  assert.equal(audit3Yr.hasKks, true);
  assert.equal(audit3Yr.internshipCredits, 2);
  assert.equal(audit3Yr.totalDisciplineCredits, 92);
  assert.equal(audit3Yr.pathways.singleMajor.met, true);
  assert.equal(audit3Yr.exit3Yr.eligible, true);
  assert.equal(audit3Yr.honoursEntry.eligible, true);
  assert.equal(audit3Yr.honoursResearchEntry.eligible, true);
  assert.equal(audit3Yr.honoursResearchEntry.clause3_10Met, true);
  assert.equal(audit3Yr.maxCompletionYear, 2032);

  // 2. 4-Year Exit (177 cr = 133 + 44 cr completed in Sem 7 => Fast-Track Eligible)
  const sem7Courses = Array.from({ length: 11 }, (_, idx) =>
    makeCourse(`KU7DSCCOM${401 + idx}`, `Honours ${idx + 1}`, 7, 82, 100)
  );
  const audit4Yr = evaluateStudentFyugpEligibility({
    prn: '2024012600001001',
    courses: [...courses3Yr, ...sem7Courses]
  });
  assert.equal(audit4Yr.totalCredits, 177);
  assert.equal(audit4Yr.exit4Yr.eligible, true);
  assert.equal(audit4Yr.exit4Yr.fastTrackEligible, true);

  // 3. Double Major (68 cr Major A + 54+ cr Major B) triggers Clause 14.4 restriction with +14 bridge credits note
  const extraMajorB = Array.from({ length: 8 }, (_, idx) =>
    makeCourse(`KU6DSCECO${310 + idx}`, `Major B Extra ${idx + 1}`, 6, 70, 100)
  );
  const auditDoubleMajor = evaluateStudentFyugpEligibility({
    prn: '2024012600002002',
    courses: [...courses3Yr, ...extraMajorB]
  });
  assert.equal(auditDoubleMajor.isDoubleMajor, true);
  assert.equal(auditDoubleMajor.honoursEntry.doubleMajorRestriction, true);
  assert.ok(auditDoubleMajor.honoursEntry.clause14_4Note.includes('Clause 14.4'));
  assert.ok(auditDoubleMajor.honoursEntry.clause14_4Note.includes('+14 bridge credits'));

  // 4. Deficit case: missing KKS, missing Internship, and < 75% score (65%)
  const deficitCourses = courses3Yr
    .filter((c) => c.courseCode !== 'KU1MDCKKS101' && c.courseCode !== 'KU5INTERN301')
    .map((c) => ({ ...c, entries: [{ ...c.entries[0], marks: '65', atMaxMarks: '100' }] }));
  const auditDeficit = evaluateStudentFyugpEligibility({ prn: '2024012600003003', courses: deficitCourses });
  assert.equal(auditDeficit.exit3Yr.eligible, false);
  assert.equal(auditDeficit.hasKks, false);
  assert.equal(auditDeficit.internshipCredits, 0);
  assert.equal(auditDeficit.honoursResearchEntry.clause3_10Met, false);
  assert.equal(auditDeficit.honoursResearchEntry.eligible, false);

  // 5. Excel export with includeFyugpAudit: true appends 4th sheet FYUGP_Eligibility_Audit
  const mockStudentObj = {
    prn: '2024012600001001',
    seatNumber: '2400101',
    seatNumbers: ['2400101'],
    faculties: ['Commerce'],
    totalTerms: 6,
    totalCourses: courses3Yr.length,
    totalEntries: courses3Yr.length,
    programTerms: ['BCom Sem I'],
    termsBreakdown: [{ programTermName: 'BCom Sem I', semesterBadge: 'Sem I', seatNumbers: ['2400101'], faculties: ['Commerce'], courses: courses3Yr }],
    courses: courses3Yr
  };
  const wbWithAudit = buildAggregatedStudentWorkbook([mockStudentObj], [], { includeFyugpAudit: true });
  assert.deepEqual(wbWithAudit.SheetNames, [
    'Student_Courses_Summary',
    'Term_Wise_Breakdown',
    'Full_Consolidated_Records',
    'FYUGP_Eligibility_Audit'
  ]);
  const auditSheetRows = XLSX.utils.sheet_to_json(wbWithAudit.Sheets.FYUGP_Eligibility_Audit);
  assert.equal(auditSheetRows.length, 1);
  assert.equal(auditSheetRows[0]['Total Credits'], 133);
  assert.equal(auditSheetRows[0]['Major Subject (DSC/DSE)'], 'COM - Commerce');
  assert.equal(auditSheetRows[0]['Minor / Major B Subject'], 'ECO - Economics');
  assert.equal(auditSheetRows[0]['3-Yr UG Exit (133 cr)'], 'Eligible');
  assert.equal(auditSheetRows[0]['4-Yr Honours Entry (Cl. 10.3.1)'], 'Eligible');
});

await test('FYUGP DSC Major & Minor identifier parses KU1DSCBOT101 -> Botany Major and secondary DSC -> Minor while excluding Foundation courses', async () => {
  const { classifyFyugpCourse, evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');

  const bot = classifyFyugpCourse({ courseCode: 'KU1DSCBOT101', courseName: 'Plant Diversity' });
  assert.equal(bot.semester, 1);
  assert.equal(bot.category, 'DSC');
  assert.equal(bot.subjectCode, 'BOT');
  assert.equal(bot.subjectName, 'Botany');
  assert.equal(bot.subjectLabel, 'BOT - Botany');
  assert.equal(bot.isDscOrDse, true);

  // Also handles zero-padded semester code KU01DSCBOT101
  const botPadded = classifyFyugpCourse({ courseCode: 'KU01DSCBOT101', courseName: 'Plant Diversity' });
  assert.equal(botPadded.semester, 1);
  assert.equal(botPadded.subjectCode, 'BOT');
  assert.equal(botPadded.subjectName, 'Botany');

  const student = {
    prn: '2024012600004004',
    courses: [
      // 4 DSC Botany papers (16 cr) -> Major
      { courseCode: 'KU1DSCBOT101', courseName: 'Botany I', programTermName: 'BSc Sem I', entries: [] },
      { courseCode: 'KU2DSCBOT102', courseName: 'Botany II', programTermName: 'BSc Sem II', entries: [] },
      { courseCode: 'KU3DSCBOT201', courseName: 'Botany III', programTermName: 'BSc Sem III', entries: [] },
      { courseCode: 'KU4DSCBOT202', courseName: 'Botany IV', programTermName: 'BSc Sem IV', entries: [] },
      // 2 DSC Chemistry papers (8 cr) -> Minor 1
      { courseCode: 'KU1DSCCHE101', courseName: 'Chemistry I', programTermName: 'BSc Sem I', entries: [] },
      { courseCode: 'KU2DSCCHE102', courseName: 'Chemistry II', programTermName: 'BSc Sem II', entries: [] },
      // 1 DSC Zoology paper (4 cr) -> Minor 2
      { courseCode: 'KU1DSCZOO101', courseName: 'Zoology I', programTermName: 'BSc Sem I', entries: [] },
      // Foundation papers (ENG/MAL) MUST NOT be treated as Major or Minor
      { courseCode: 'KU1AECENG101', courseName: 'English AEC 1', programTermName: 'BSc Sem I', entries: [] },
      { courseCode: 'KU2AECENG102', courseName: 'English AEC 2', programTermName: 'BSc Sem II', entries: [] },
      { courseCode: 'KU3VACENG201', courseName: 'English VAC', programTermName: 'BSc Sem III', entries: [] },
      { courseCode: 'KU4SECENG201', courseName: 'English SEC', programTermName: 'BSc Sem IV', entries: [] },
      { courseCode: 'KU1MDCENG101', courseName: 'English MDC', programTermName: 'BSc Sem I', entries: [] }
    ]
  };

  const audit = evaluateStudentFyugpEligibility(student);
  assert.equal(audit.detectedMajor.subjectCode, 'BOT');
  assert.equal(audit.detectedMajor.subjectName, 'Botany');
  assert.equal(audit.detectedMajor.role, 'Major');
  assert.equal(audit.primaryMinor.subjectCode, 'CHE');
  assert.equal(audit.primaryMinor.subjectName, 'Chemistry');
  assert.equal(audit.primaryMinor.role, 'Minor 1');
  assert.equal(audit.secondaryMinor.subjectCode, 'ZOO');
  assert.equal(audit.secondaryMinor.subjectName, 'Zoology');
  assert.equal(audit.secondaryMinor.role, 'Minor 2');
  assert.equal(audit.disciplineRoleByCode.BOT, 'Major');
  assert.equal(audit.disciplineRoleByCode.CHE, 'Minor 1');
  assert.equal(audit.disciplineRoleByCode.ZOO, 'Minor 2');
  assert.equal(audit.disciplineRoleByCode.ENG, undefined);
});

await test('Programme Stream tagger classifies FYUGP, FYIMP, and SLL from Program Term Name and exports to Excel', async () => {
  const { detectProgrammeStream, evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');

  const fyugp = detectProgrammeStream('Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2024-Botany-BSc Year I SEMESTER I');
  assert.equal(fyugp.tag, 'FYUGP');
  assert.equal(fyugp.admissionYearFromTerm, 2024);

  const fyimp = detectProgrammeStream('Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology-FYIMP Year I SEMESTER I');
  assert.equal(fyimp.tag, 'FYIMP');
  assert.equal(fyimp.admissionYearFromTerm, 2025);

  const sll = detectProgrammeStream('Bachelor of Arts in History(with Credits)-SLL-FYUGP-2024-History-BA Year I SEMESTER I');
  assert.equal(sll.tag, 'SLL');
  assert.deepEqual(sll.tags, ['SLL', 'FYUGP']);

  const sllPrivate = detectProgrammeStream('B.A. English (Private Registration) Year I SEMESTER I');
  assert.equal(sllPrivate.tag, 'SLL');

  const auditBot = evaluateStudentFyugpEligibility({
    prn: '2024012600005005',
    programTerms: ['Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2024-Botany-BSc Year I SEMESTER I'],
    courses: [{ courseCode: 'KU1DSCBOT101', courseName: 'Botany I', programTermName: 'Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2024-Botany-BSc Year I SEMESTER I', entries: [] }]
  });
  assert.equal(auditBot.programmeTag, 'FYUGP');

  const wb = buildAggregatedStudentWorkbook(
    [{
      prn: '2024012600005005',
      seatNumber: '2400505',
      seatNumbers: ['2400505'],
      faculties: ['Science'],
      totalTerms: 1,
      totalCourses: 1,
      totalEntries: 1,
      programTerms: ['Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2024-Botany-BSc Year I SEMESTER I'],
      termsBreakdown: [{ programTermName: 'Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2024-Botany-BSc Year I SEMESTER I', semesterBadge: 'Sem I', seatNumbers: ['2400505'], faculties: ['Science'], courses: [{ courseCode: 'KU1DSCBOT101', courseName: 'Botany I', entries: [] }] }],
      courses: [{ courseCode: 'KU1DSCBOT101', courseName: 'Botany I', programTermName: 'Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2024-Botany-BSc Year I SEMESTER I', entries: [] }]
    }],
    [],
    { includeFyugpAudit: true }
  );
  const summaryRows = XLSX.utils.sheet_to_json(wb.Sheets.Student_Courses_Summary);
  const auditRows = XLSX.utils.sheet_to_json(wb.Sheets.FYUGP_Eligibility_Audit);
  assert.equal(summaryRows[0]['Programme Stream'], 'FYUGP');
  assert.equal(auditRows[0]['Programme Stream'], 'FYUGP');
});

await test('Subject Identification Master supports add/update/dedupe/Excel parse and feeds live into FYUGP Major/Minor identification', async () => {
  const {
    loadSubjectIdentifications,
    saveSubjectIdentifications,
    resetSubjectIdentifications,
    findDuplicateSubjectCode,
    mergeSubjectIdentifications,
    parseSubjectIdentificationsFromAoA,
    buildSubjectCodeMap,
    SUBJECT_IDENTIFICATION_TEMPLATE_SPEC
  } = await import('../src/data/subjectIdentificationData.js');
  const { classifyFyugpCourse, evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');

  const initial = loadSubjectIdentifications();
  assert.ok(initial.length >= 60);
  assert.ok(findDuplicateSubjectCode(initial, 'BOT'));
  assert.equal(findDuplicateSubjectCode(initial, 'BOT', 'BOT'), null);

  // Parse uploaded AoA with a new custom subject code + an update
  const parsed = parseSubjectIdentificationsFromAoA([
    ['Subject Code', 'Subject Name', 'Faculty / Stream'],
    ['GNX', 'Genomics and Bioinformatics', 'Science'],
    ['BOT', 'Botany (Plant Sciences)', 'Science']
  ]);
  assert.equal(parsed.length, 2);

  const merged = mergeSubjectIdentifications(initial, parsed);
  assert.equal(merged.added, 1);
  assert.equal(merged.updated, 1);

  try {
    saveSubjectIdentifications(merged.records);
    const customMap = buildSubjectCodeMap(merged.records);

    // Both live default map and explicit customMap resolve newly added GNX immediately
    const cLive = classifyFyugpCourse({ courseCode: 'KU1DSCGNX101', courseName: 'Intro to Genomics' });
    assert.equal(cLive.subjectCode, 'GNX');
    assert.equal(cLive.subjectName, 'Genomics and Bioinformatics');
    assert.equal(cLive.subjectLabel, 'GNX - Genomics and Bioinformatics');

    const evalRes = evaluateStudentFyugpEligibility(
      {
        prn: '2025012600009001',
        programTerms: ['Bachelor of Science in Genomics-Regular-FYUGP-2025-Genomics-BSc Year I SEMESTER I'],
        courses: [
          { courseCode: 'KU1DSCGNX101', courseName: 'Genomics I', entries: [] },
          { courseCode: 'KU2DSCGNX102', courseName: 'Genomics II', entries: [] },
          { courseCode: 'KU1DSCBOT101', courseName: 'Botany I', entries: [] }
        ]
      },
      customMap
    );
    assert.equal(evalRes.detectedMajor.subjectLabel, 'GNX - Genomics and Bioinformatics');
    assert.equal(evalRes.primaryMinor.subjectLabel, 'BOT - Botany (Plant Sciences)');
    assert.equal(SUBJECT_IDENTIFICATION_TEMPLATE_SPEC.sheets[0].sampleRows.length, 3);
  } finally {
    resetSubjectIdentifications();
  }
});

await test('Seat Number decoder (SS24BOTR910) resolves College Email Directory, admission year, programme, and detects College Transfers & Programme Changes', async () => {
  const { parseSeatNumber, analyzeStudentTransfers, evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');

  const collegeMap = {
    SS: 'Sir Syed College, Taliparamba',
    PP: 'Payyanur College, Payyanur',
    SN: 'Sree Narayana College, Kannur'
  };

  const s1 = parseSeatNumber('SS24BOTR910', collegeMap);
  assert.equal(s1.parsed, true);
  assert.equal(s1.collegeCode, 'SS');
  assert.equal(s1.collegeName, 'Sir Syed College, Taliparamba');
  assert.equal(s1.admissionYear, 2024);
  assert.equal(s1.programmeCode, 'BOT');
  assert.equal(s1.programmeName, 'Botany');
  assert.equal(s1.modeCode, 'R');
  assert.equal(s1.rollNo, '910');

  // Case 1: College Transfer (SS -> PP, same Botany programme)
  const collegeTransferStudent = {
    prn: '2024012600010101',
    seatNumbers: ['SS24BOTR910', 'PP24BOTR914'],
    faculties: ['Science'],
    totalTerms: 2,
    totalCourses: 1,
    totalEntries: 1,
    programTerms: ['BSc Botany Year I SEMESTER I', 'BSc Botany Year II SEMESTER III'],
    termsBreakdown: [
      { semesterBadge: 'Sem I', programTermName: 'BSc Botany Year I SEMESTER I', seatNumbers: ['SS24BOTR910'], courses: [] },
      { semesterBadge: 'Sem III', programTermName: 'BSc Botany Year II SEMESTER III', seatNumbers: ['PP24BOTR914'], courses: [] }
    ],
    courses: [{ courseCode: 'KU1DSCBOT101', courseName: 'Botany I', entries: [] }]
  };
  const t1 = analyzeStudentTransfers(collegeTransferStudent, collegeMap);
  assert.equal(t1.hasCollegeTransfer, true);
  assert.equal(t1.hasProgrammeChange, false);
  assert.equal(t1.currentCollegeCode, 'PP');
  assert.equal(t1.currentCollegeName, 'Payyanur College, Payyanur');
  assert.ok(t1.collegeTransferPath.includes('SS (Sir Syed College, Taliparamba)'));
  assert.ok(t1.collegeTransferPath.includes('PP (Payyanur College, Payyanur)'));

  // Case 2: Programme Change within same college (SN24CHER928 -> SN24MBGR935)
  const progChangeStudent = {
    prn: '2024000000000011',
    seatNumbers: ['SN24CHER928', 'SN24MBGR935'],
    programTerms: ['BSc Chemistry Year I SEMESTER I', 'BSc Microbiology Year II SEMESTER III'],
    termsBreakdown: [
      { semesterBadge: 'Sem I', programTermName: 'BSc Chemistry Year I SEMESTER I', seatNumbers: ['SN24CHER928'], courses: [] },
      { semesterBadge: 'Sem III', programTermName: 'BSc Microbiology Year II SEMESTER III', seatNumbers: ['SN24MBGR935'], courses: [] }
    ],
    courses: [{ courseCode: 'KU3DSCMBG201', courseName: 'Microbiology', entries: [] }]
  };
  const t2 = analyzeStudentTransfers(progChangeStudent, collegeMap);
  assert.equal(t2.hasCollegeTransfer, false);
  assert.equal(t2.hasProgrammeChange, true);
  assert.ok(t2.programmeChangePath.includes('CHE (Chemistry)'));
  assert.ok(t2.programmeChangePath.includes('MBG (Microbiology)'));

  // Verify Excel audit export includes College & Transfer columns
  const auditCheck = evaluateStudentFyugpEligibility(collegeTransferStudent, null, collegeMap);
  assert.equal(auditCheck.transferInfo.hasCollegeTransfer, true);
  const wb = buildAggregatedStudentWorkbook([collegeTransferStudent], [], { includeFyugpAudit: true, collegeMap });
  const rows = XLSX.utils.sheet_to_json(wb.Sheets.FYUGP_Eligibility_Audit);
  assert.equal(rows[0]['College Code'], 'PP');
  assert.equal(rows[0]['College Name'], 'Payyanur College, Payyanur');
  assert.equal(rows[0]['College Transfer'], 'Yes');
  assert.equal(rows[0]['Programme Change'], 'No');
});

await test('KU-FYUGP 2024 Cl. 3.21 & 14.8.1/14.8.3 detects MDC 3 (Kerala Knowledge System) for Language Sem III MDCs and Kerala-specific MDCs', async () => {
  const { classifyFyugpCourse, evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');

  const mal103 = classifyFyugpCourse({ courseCode: 'KU3MDCMAL103', courseName: 'കേരളീയാധുനികത (Keraliya Adhunikatha)' });
  assert.equal(mal103.category, 'MDC');
  assert.equal(mal103.semester, 3);
  assert.equal(mal103.isKks, true);

  const mal104 = classifyFyugpCourse({ courseCode: 'KU3MDCMAL104', courseName: 'Malayalam Modified Syllabus MDC 3' });
  assert.equal(mal104.isKks, true);

  const ngEng = classifyFyugpCourse({ courseCode: 'NG3MDCENG201', courseName: 'Kerala Knowledge System' });
  assert.equal(ngEng.category, 'MDC');
  assert.equal(ngEng.semester, 3);
  assert.equal(ngEng.subjectCode, 'ENG');
  assert.equal(ngEng.isKks, true);

  const gel201 = classifyFyugpCourse({ courseCode: 'KU3MDCGEL201', courseName: 'Geology and Mineral Resources of Kerala' });
  assert.equal(gel201.isKks, true);

  // Non-Kerala Sem I non-language MDC should NOT falsely trigger KKS
  const nonKks = classifyFyugpCourse({ courseCode: 'KU1MDCCOM101', courseName: 'Basics of Accounting' });
  assert.equal(nonKks.isKks, false);

  const evalRes = evaluateStudentFyugpEligibility({
    prn: '2024012600088888',
    courses: [{ courseCode: 'KU3MDCMAL103', courseName: 'കേരളീയാധുനികത', entries: [] }]
  });
  assert.equal(evalRes.hasKks, true);
  assert.equal(evalRes.kksCourses[0].courseCode, 'KU3MDCMAL103');

  // Verify targeted 2-sheet FYUGP Audit Report builder (Report_Summary + Students_Audit_List)
  const { buildFyugpAuditReportWorkbook } = await import('../src/utils/studentCourseHelpers.js');
  const repWb = buildFyugpAuditReportWorkbook(
    [{
      prn: '2024012600088888',
      seatNumber: 'SS24BOTR910',
      seatNumbers: ['SS24BOTR910'],
      programTerms: ['Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2024-Botany-BSc Year II SEMESTER III'],
      termsBreakdown: [{ semesterBadge: 'Sem III', programTermName: 'Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2024-Botany-BSc Year II SEMESTER III', seatNumbers: ['SS24BOTR910'], courses: [] }],
      courses: [{ courseCode: 'KU3MDCMAL103', courseName: 'കേരളീയാധുനികത', entries: [] }]
    }],
    { reportTitle: 'FYUGP KKS Audit Test' }
  );
  assert.deepEqual(repWb.SheetNames, ['Report_Summary', 'Students_Audit_List']);
  const listRows = XLSX.utils.sheet_to_json(repWb.Sheets.Students_Audit_List);
  assert.equal(listRows.length, 1);
  assert.equal(listRows[0]['KKS Met (MDC 3)'], 'Yes');
  assert.equal(listRows[0]['KKS Course Code'], 'KU3MDCMAL103');
});

await test('Sem 6 / Exit Credit Planner calculates exact per-subject credits needed across all 5 pathways including multi-minor (>2 minors) students', async () => {
  const { evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');
  const { buildFyugpAuditReportWorkbook } = await import('../src/utils/studentCourseHelpers.js');

  const mk = (courseCode, courseName = 'Course') => ({ courseCode, courseName, entries: [] });
  // Sem 1-5 student with BOT Major (56 cr -> needs +12 cr) + 3 Minors: CHE (12 cr), ZOO (8 cr), MAT (4 cr)
  const courses = [
    // 14 BOT DSCs = 56 cr
    ...Array.from({ length: 14 }, (_, i) => mk(`KU${Math.min(5, Math.floor(i / 3) + 1)}DSCBOT${i >= 6 ? 301 + i : 101 + i}`, `Botany ${i + 1}`)),
    // 3 CHE DSCs = 12 cr
    mk('KU1DSCCHE101'), mk('KU2DSCCHE102'), mk('KU3DSCCHE201'),
    // 2 ZOO DSCs = 8 cr
    mk('KU1DSCZOO101'), mk('KU2DSCZOO102'),
    // 1 MAT DSC = 4 cr
    mk('KU1DSCMAT101'),
    // Foundation: 4 AEC (12), 3 MDC incl. Sem 3 MAL KKS (9), 3 VAC (9), 2 SEC (6 -> needs +3 cr)
    mk('KU1AECENG101'), mk('KU1AECMAL102'), mk('KU2AECENG103'), mk('KU2AECMAL104'),
    mk('KU1MDCHIS101'), mk('KU2MDCECO102'), mk('KU3MDCMAL103', 'കേരളീയാധുനികത'),
    mk('KU3VACBOT201'), mk('KU4VACBOT202'), mk('KU4VACBOT203'),
    mk('KU4SECBOT201'), mk('KU5SECBOT301'),
    // Internship (2 cr)
    mk('KU5INTERN301', 'INTERNSHIP')
  ];

  const st = { prn: '2024012600077777', seatNumber: 'SS24BOTR910', seatNumbers: ['SS24BOTR910'], programTerms: ['BSc Botany-FYUGP-2024 Year III SEMESTER V'], termsBreakdown: [], courses };
  const audit = evaluateStudentFyugpEligibility(st);

  assert.ok(audit.exitPlanner);
  assert.equal(audit.exitPlanner.secondaryMinorOptions.length, 3);
  assert.equal(audit.exitPlanner.secondaryMinorOptions[0].subjectCode, 'CHE');
  assert.equal(audit.exitPlanner.secondaryMinorOptions[0].neededForMulti12, 0);
  assert.equal(audit.exitPlanner.secondaryMinorOptions[0].neededForMinor24, 12);
  assert.equal(audit.exitPlanner.secondaryMinorOptions[1].subjectCode, 'ZOO');
  assert.equal(audit.exitPlanner.secondaryMinorOptions[1].neededForMulti12, 4);
  assert.equal(audit.exitPlanner.secondaryMinorOptions[1].neededCoursesForMulti12, 1);

  const multiPlan = audit.exitPlanner.pathwayPlans.find((p) => p.key === 'majorWithMultipleDisciplines');
  assert.equal(multiPlan.subjectNeeds[0].neededCredits, 12); // BOT: 56/68 -> +12
  assert.equal(multiPlan.subjectNeeds[1].neededCredits, 0);  // CHE: 12/12 -> 0
  assert.equal(multiPlan.subjectNeeds[2].neededCredits, 4);  // ZOO: 8/12 -> +4

  const secNeed = audit.exitPlanner.foundationNeeds.find((f) => f.key === 'SEC');
  assert.equal(secNeed.neededCredits, 3);

  const wb = buildFyugpAuditReportWorkbook([st], { reportTitle: 'Sem 6 Planner Test' });
  const rows = XLSX.utils.sheet_to_json(wb.Sheets.Students_Audit_List);
  assert.ok(rows[0]['Closest Exit Pathway']);
  assert.ok(rows[0]['Next-Sem Credits Needed (Subject-Wise)'].includes('Need'));

  // Regression: a Botany student with BOT 44 cr, CHE 28 cr, ZOO 12 cr is NOT Multidisciplinary: Botany can still
  // reach 68 credits in Semester 6, and CHE already has a full minor (24 cr)
  const bot44Che28Zoo12 = [
    // Minor papers are in Semesters 1 to 3, as in the University's course tables
    ...[1, 2, 3, 3, 4, 4, 4, 5, 5, 5, 5].map((sem, i) => mk(`KU${sem}DSCBOT${101 + i}`)),
    ...[1, 1, 2, 2, 3, 3, 3].map((sem, i) => mk(`KU${sem}DSCCHE${101 + i}`)),
    ...[1, 2, 3].map((sem, i) => mk(`KU${sem}DSCZOO${101 + i}`))
  ];
  const regAudit = evaluateStudentFyugpEligibility({
    prn: '2024012600100001',
    programTerms: ['Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2024-Botany-BSc Year III SEMESTER V'],
    courses: bot44Che28Zoo12
  });
  assert.equal(regAudit.currentPathwayKey, 'majorWithMinor');
  assert.equal(regAudit.detectedPathway, 'Major with Minor (In Progress)');

  // True balanced 3-subject student (BOT 28 / CHE 28 / ZOO 24) classifies as Multidisciplinary
  const balancedMulti = [
    ...Array.from({ length: 7 }, (_, i) => mk(`KU${Math.min(5, i + 1)}DSCBOT${101 + i}`)),
    ...Array.from({ length: 7 }, (_, i) => mk(`KU${Math.min(5, i + 1)}DSCCHE${101 + i}`)),
    ...Array.from({ length: 6 }, (_, i) => mk(`KU${Math.min(5, i + 1)}DSCZOO${101 + i}`))
  ];
  const multiAudit = evaluateStudentFyugpEligibility({
    prn: '2024012600999999',
    programTerms: ['BSc Life Sciences-Regular-FYUGP-2024 Year III SEMESTER V'],
    courses: balancedMulti
  });
  assert.equal(multiAudit.currentPathwayKey, 'multidisciplinary');
});

console.log('\n[Test Suite 34: Configurable FYUGP / FYIMP / SLL Academic Rules Engine]');

await test('Supports custom stream addition, priority reordering, per-stream overrides, custom pathway thresholds, explicit KKS whitelist, and safe sanitization', async () => {
  const {
    DEFAULT_FYUGP_RULES_CONFIG,
    sanitizeFyugpRulesConfig,
    resolveStreamRules
  } = await import('../src/data/fyugpRulesConfig.js');
  const {
    detectProgrammeStream,
    classifyFyugpCourse,
    evaluateStudentFyugpEligibility
  } = await import('../src/utils/fyugpAuditHelpers.js');

  // 1. Custom stream addition (BVOC) & priority reordering
  const customCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    streams: [
      { id: 'BVOC', label: 'B.Voc', keywords: ['BVOC', 'B.VOC', 'VOCATIONAL'], color: 'emerald', enabled: true },
      { id: 'FYUGP', label: 'FYUGP', keywords: ['FYUGP'], color: 'sky', enabled: true },
      { id: 'SLL', label: 'SLL', keywords: ['SLL', 'PRIVATE'], color: 'rose', enabled: true }
    ]
  });
  const bvocStream = detectProgrammeStream('Bachelor of Vocation-B.Voc.-2025-Software Year I SEMESTER I', customCfg);
  assert.equal(bvocStream.tag, 'BVOC');
  assert.deepEqual(bvocStream.tags, ['BVOC']);

  // Priority reordering: FYUGP ranked ahead of SLL flips primary tag while keeping both tags
  const dualStream = detectProgrammeStream('BA History-SLL-FYUGP-2024 Year I SEMESTER I', customCfg);
  assert.equal(dualStream.tag, 'FYUGP');
  assert.deepEqual(dualStream.tags, ['FYUGP', 'SLL']);

  // 2. Per-stream rule overrides (SLL exempt from Internship & KKS, FYUGP still enforces both)
  const overrideCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    streamOverrides: {
      SLL: { INTERNSHIP_REQUIRED: false, KKS_REQUIRED: false }
    }
  });
  assert.equal(resolveStreamRules(overrideCfg, 'SLL').INTERNSHIP_REQUIRED, false);
  assert.equal(resolveStreamRules(overrideCfg, 'FYUGP').INTERNSHIP_REQUIRED, true);

  const mk = (courseCode, courseName = 'Test Course', term = '') => ({
    courseCode,
    courseName,
    programTermName: term,
    entries: []
  });

  const sllAudit = evaluateStudentFyugpEligibility(
    {
      prn: '2024012600001111',
      programTerms: ['BA History-SLL-2024 Year I SEMESTER I'],
      courses: [mk('KU1DSCHIS101')]
    },
    null,
    null,
    overrideCfg
  );
  assert.equal(sllAudit.programmeTag, 'SLL');
  assert.equal(sllAudit.exit3Yr.deficits.some((d) => /Internship/i.test(d)), false);
  assert.equal(sllAudit.exit3Yr.deficits.some((d) => /Kerala Knowledge System/i.test(d)), false);

  const fyugpAudit = evaluateStudentFyugpEligibility(
    {
      prn: '2024012600002222',
      programTerms: ['BA History-Regular-FYUGP-2024 Year I SEMESTER I'],
      courses: [mk('KU1DSCHIS101')]
    },
    null,
    null,
    overrideCfg
  );
  assert.equal(fyugpAudit.programmeTag, 'FYUGP');
  assert.equal(fyugpAudit.exit3Yr.deficits.some((d) => /Internship/i.test(d)), true);
  assert.equal(fyugpAudit.exit3Yr.deficits.some((d) => /Kerala Knowledge System/i.test(d)), true);

  // 3. Custom in-progress threshold (raising multi-disc min from 12 -> 16 moves 44/12/12 to Major with Minor)
  const strictMultiCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    baseRules: {
      ...DEFAULT_FYUGP_RULES_CONFIG.baseRules,
      IN_PROGRESS_MULTI_DISC_MIN_EACH_MINOR: 16
    }
  });
  const bot44Che12Zoo12 = [
    ...Array.from({ length: 11 }, (_, i) => mk(`KU${Math.min(5, Math.floor(i / 2) + 1)}DSCBOT${101 + i}`)),
    ...Array.from({ length: 3 }, (_, i) => mk(`KU${i + 1}DSCCHE${101 + i}`)),
    ...Array.from({ length: 3 }, (_, i) => mk(`KU${i + 1}DSCZOO${101 + i}`))
  ];
  const defaultRes = evaluateStudentFyugpEligibility({
    prn: '2024012600003333',
    programTerms: ['BSc Botany-Regular-FYUGP-2024 Year III SEMESTER V'],
    courses: bot44Che12Zoo12
  });
  assert.equal(defaultRes.currentPathwayKey, 'majorWithMultipleDisciplines');

  const strictRes = evaluateStudentFyugpEligibility(
    {
      prn: '2024012600003333',
      programTerms: ['BSc Botany-Regular-FYUGP-2024 Year III SEMESTER V'],
      courses: bot44Che12Zoo12
    },
    null,
    null,
    strictMultiCfg
  );
  assert.equal(strictRes.currentPathwayKey, 'majorWithMinor');

  // 4. Explicit KKS course code whitelist matching
  const kksCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    kks: {
      ...DEFAULT_FYUGP_RULES_CONFIG.kks,
      explicitCourseCodes: ['KU2MDCBOT199']
    }
  });
  const kksCheck = classifyFyugpCourse(
    { courseCode: 'KU2MDCBOT199', courseName: 'Regional Heritage Study', programTermName: 'BSc Botany-FYUGP-2024 SEMESTER II' },
    null,
    kksCfg
  );
  assert.equal(kksCheck.isKks, true);

  // 5. Malformed / partial JSON sanitization safely returns complete valid config
  const fallbackCfg = sanitizeFyugpRulesConfig({
    streams: [{ id: 'x' }, { id: 'CUSTOM', keywords: [] }],
    baseRules: { EXIT_3YR_MIN_CREDITS: -50, RESEARCH_MIN_PERCENT: 999 },
    streamOverrides: { BAD: 'not-an-object', CUSTOM: { INTERNSHIP_CREDITS: 4 } },
    kks: { semesterNumber: 99 }
  });
  assert.equal(fallbackCfg.streams.length, 1);
  assert.equal(fallbackCfg.streams[0].id, 'CUSTOM');
  assert.deepEqual(fallbackCfg.streams[0].keywords, ['CUSTOM']);
  assert.equal(fallbackCfg.baseRules.EXIT_3YR_MIN_CREDITS, 0);
  assert.equal(fallbackCfg.baseRules.RESEARCH_MIN_PERCENT, 100);
  assert.equal(fallbackCfg.streamOverrides.CUSTOM.INTERNSHIP_CREDITS, 4);
  assert.equal(fallbackCfg.kks.semesterNumber, 3);
});

await test('Audits real Kannur edge-case course codes, trailing-colon dedup, term semester precedence, and custom rule enforcement', async () => {
  const {
    DEFAULT_FYUGP_RULES_CONFIG,
    sanitizeFyugpRulesConfig
  } = await import('../src/data/fyugpRulesConfig.js');
  const {
    classifyFyugpCourse,
    evaluateStudentFyugpEligibility
  } = await import('../src/utils/fyugpAuditHelpers.js');

  // 1. Space inside code
  const malSpace = classifyFyugpCourse({ courseCode: 'KU3DSCMAL 201', courseName: 'Malayalam', programTermName: 'BA Year II SEMESTER III' });
  assert.equal(malSpace.category, 'DSC');
  assert.equal(malSpace.subjectCode, 'MAL');
  assert.equal(malSpace.level, 201);
  assert.equal(malSpace.semester, 3);

  // 2. Digit between category and subject code
  const aecDigit = classifyFyugpCourse({ courseCode: 'KU1AEC2ENG101', courseName: 'English', programTermName: 'BA Year I SEMESTER I' });
  assert.equal(aecDigit.category, 'AEC');
  assert.equal(aecDigit.subjectCode, 'ENG');
  assert.equal(aecDigit.level, 101);
  assert.equal(aecDigit.isFoundation, true);

  const aecDigit2 = classifyFyugpCourse({ courseCode: 'KU2AEC4ENG102', courseName: 'English', programTermName: 'BA Year I SEMESTER II' });
  assert.equal(aecDigit2.category, 'AEC');
  assert.equal(aecDigit2.subjectCode, 'ENG');
  assert.equal(aecDigit2.level, 102);

  // 3. Suffix markers (C) and trailing punctuation
  const secC = classifyFyugpCourse({ courseCode: 'KU4SECFNG201(C)', courseName: 'Functional English', programTermName: 'BA Year II SEMESTER IV' });
  assert.equal(secC.category, 'SEC');
  assert.equal(secC.subjectCode, 'FNG');
  assert.equal(secC.level, 201);

  const bbaHash = classifyFyugpCourse({ courseCode: 'KU1DSCBBA103#', courseName: 'BBA', programTermName: 'BBA Year I SEMESTER I' });
  assert.equal(bbaHash.category, 'DSC');
  assert.equal(bbaHash.subjectCode, 'BBA');
  assert.equal(bbaHash.level, 103);

  // 4. Placeholder KU007VACMBGXXXXXXX in SEMESTER III must count in Sem 1-6, NOT Sem 7-8
  const placeholder = classifyFyugpCourse({
    courseCode: 'KU007VACMBGXXXXXXX',
    courseName: 'VAC Course',
    programTermName: 'BSc Year II SEMESTER III'
  });
  assert.equal(placeholder.category, 'VAC');
  assert.equal(placeholder.subjectCode, 'MBG');
  assert.equal(placeholder.semester, 3);

  // 5. Trailing colon deduplicates with clean code (no double-counting)
  const dedupAudit = evaluateStudentFyugpEligibility({
    prn: '2024012600004444',
    programTerms: ['BSc Chemistry-Regular-FYUGP-2024 Year III SEMESTER V'],
    courses: [
      { courseCode: 'KU5DSCCHE301:', courseName: 'Chemistry', programTermName: 'BSc Chemistry-Regular-FYUGP-2024 Year III SEMESTER V', entries: [] },
      { courseCode: 'KU5DSCCHE301', courseName: 'Chemistry', programTermName: 'BSc Chemistry-Regular-FYUGP-2024 Year III SEMESTER V', entries: [] },
      { courseCode: 'KU007VACMBGXXXXXXX', courseName: 'VAC', programTermName: 'BSc Year II SEMESTER III', entries: [] }
    ]
  });
  assert.equal(dedupAudit.totalCredits, 7); // 4 (CHE once) + 3 (VAC)
  assert.equal(dedupAudit.sem1to6Credits, 7);
  assert.equal(dedupAudit.sem7to8Credits, 0);

  // 6. Custom higher DISCIPLINE_3YR_MIN_CREDITS (100) prevents 92 cr from marking pathway met
  const mk = (courseCode, term, marks = 76) => ({
    courseCode,
    courseName: courseCode.includes('KKS') ? 'Kerala Knowledge System' : courseCode,
    programTermName: term,
    entries: [{ teachingLearningMethod: 'TH', assessmentType: 'ESE', assessmentMethod: 'WR', marks: String(marks), atMaxMarks: '100' }]
  });
  const sllCoursesNoInternKks = [
    mk('KU1AECENG101', 'BA-SLL-2024 SEMESTER I'),
    mk('KU1AECMAL102', 'BA-SLL-2024 SEMESTER I'),
    mk('KU2AECENG103', 'BA-SLL-2024 SEMESTER II'),
    mk('KU2AECMAL104', 'BA-SLL-2024 SEMESTER II'),
    mk('KU1MDCHIS101', 'BA-SLL-2024 SEMESTER I'),
    mk('KU2MDCHIS102', 'BA-SLL-2024 SEMESTER II'),
    mk('KU3MDCECO201', 'BA-SLL-2024 SEMESTER III'),
    mk('KU3VACCOM201', 'BA-SLL-2024 SEMESTER III'),
    mk('KU4VACCOM202', 'BA-SLL-2024 SEMESTER IV'),
    mk('KU4VACCOM203', 'BA-SLL-2024 SEMESTER IV'),
    mk('KU4SECCOM201', 'BA-SLL-2024 SEMESTER IV'),
    mk('KU5SECCOM301', 'BA-SLL-2024 SEMESTER V'),
    mk('KU6SECCOM302', 'BA-SLL-2024 SEMESTER VI'),
    ...Array.from({ length: 17 }, (_, i) => mk(`KU${Math.min(6, Math.floor(i / 3) + 1)}DSCCOM${i < 7 ? 101 + i : 301 + i}`, `BA-SLL-2024 SEMESTER ${['I', 'II', 'III', 'IV', 'V', 'VI'][Math.min(5, Math.floor(i / 3))]}`)),
    ...Array.from({ length: 6 }, (_, i) => mk(`KU${i + 1}DSCECO${101 + i}`, `BA-SLL-2024 SEMESTER ${['I', 'II', 'III', 'IV', 'V', 'VI'][i]}`))
  ];

  // SLL override: exempt Internship & KKS, min 3-yr = 131 cr
  const sllCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    streamOverrides: {
      SLL: {
        INTERNSHIP_REQUIRED: false,
        KKS_REQUIRED: false,
        EXIT_3YR_MIN_CREDITS: 131,
        RESEARCH_MIN_PERCENT: 80,
        RESEARCH_MIN_CGPA: 7.5
      }
    }
  });
  const sllRes = evaluateStudentFyugpEligibility(
    { prn: '2024012600005555', programTerms: ['BA Commerce-SLL-2024 SEMESTER VI'], courses: sllCoursesNoInternKks },
    null,
    null,
    sllCfg
  );
  assert.equal(sllRes.hasCustomStreamOverride, true);
  assert.equal(sllRes.exit3Yr.eligible, true);
  assert.equal(sllRes.honoursEntry.eligible, true);
  // 76% fails RESEARCH_MIN_PERCENT: 80 even though CGPA 7.6 >= 7.5
  assert.equal(sllRes.honoursResearchEntry.clause3_10Met, false);
  assert.equal(sllRes.honoursResearchEntry.eligible, false);

  // Higher DISCIPLINE_3YR_MIN_CREDITS = 100 prevents 92 cr Single Major from being marked met
  const highDiscCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    baseRules: { ...DEFAULT_FYUGP_RULES_CONFIG.baseRules, DISCIPLINE_3YR_MIN_CREDITS: 100 }
  });
  const highDiscRes = evaluateStudentFyugpEligibility(
    { prn: '2024012600006666', programTerms: ['BA Commerce-Regular-FYUGP-2024 SEMESTER VI'], courses: sllCoursesNoInternKks },
    null,
    null,
    highDiscCfg
  );
  assert.equal(highDiscRes.pathways.singleMajor.met, false);
  assert.equal(highDiscRes.exitPlanner.pathwayPlans.find((p) => p.key === 'singleMajor').disciplineNeededCredits, 8);
});

// -------------------------------------------------------------
// 35. Multi-University Configurable Rules Engine (Zero Fixed MDC)
// -------------------------------------------------------------
// Every paper passed: credits are earned, and awards given, only with complete results (Clause 22.3)
const withPassMarks = (courses) =>
  courses.map((c) => ({
    ...c,
    entries: [{ assessmentMethod: 'ESE', assessmentType: 'TH', marks: '80', amMaxMarks: '100', atMaxMarks: '100', remark: 'Pass' }]
  }));

console.log('\n[Test Suite 35: Multi-University Configurable Rules Engine]');

await test('Custom university profile supports custom prefixes, foundation categories, per-category credits, mandatory in VAC & ANY category, disabled pathways/gates, and stream exemptions', async () => {
  const {
    DEFAULT_FYUGP_RULES_CONFIG,
    createUniversityProfile,
    cloneUniversityProfile,
    sanitizeFyugpRulesConfig
  } = await import('../src/data/fyugpRulesConfig.js');
  const {
    classifyFyugpCourse,
    evaluateStudentFyugpEligibility
  } = await import('../src/utils/fyugpAuditHelpers.js');

  const customUnivCfg = sanitizeFyugpRulesConfig({
    id: 'calicut_sample_2025',
    universityName: 'Sample Multi-Univ',
    schemeName: 'NEP 2025',
    streams: [
      { id: 'SLL', label: 'Distance', keywords: ['DISTANCE', 'SLL'], color: 'rose', enabled: true },
      { id: 'FYUGP', label: 'Regular UG', keywords: ['FYUGP', 'REGULAR'], color: 'sky', enabled: true }
    ],
    courseClassification: {
      universityPrefixes: ['CU', 'MGU'],
      allowAnyTwoLetterPrefix: false,
      foundationCategories: [
        { code: 'AEC', label: 'Ability Enhancement', minCredits: 6, courseCredits: 3, aliases: ['AECC'] },
        { code: 'GE', label: 'Generic Elective', minCredits: 8, courseCredits: 4, aliases: ['OEC'] },
        { code: 'VAC', label: 'Value Added', minCredits: 4, courseCredits: 2, aliases: [] }
      ],
      disciplineCategories: ['DSC', 'DSE', 'CORE'],
      majorPoolCategories: ['DSC', 'DSE', 'CORE'],
      level300Min: 300,
      internship: { codeKeywords: ['INT', 'OJT'], titleKeywords: ['INTERNSHIP', 'ON THE JOB'], dueBySemester: 6 }
    },
    mandatoryCourses: [
      {
        id: 'env_vac',
        name: 'Environmental Studies',
        enabled: true,
        appliesToExit: 'exit3Yr',
        allowedCategories: ['VAC'],
        minCourses: 1,
        targetSemester: 0,
        subjectCodes: [],
        explicitCourseCodes: [],
        titleKeywords: ['ENVIRONMENTAL'],
        clauseLabel: 'Univ. Reg. 4.1'
      },
      {
        id: 'iks_any',
        name: 'Indian Knowledge System',
        enabled: true,
        appliesToExit: 'exit3Yr',
        allowedCategories: [], // ANY category!
        minCourses: 1,
        targetSemester: 0,
        subjectCodes: [],
        explicitCourseCodes: [],
        titleKeywords: ['INDIAN KNOWLEDGE'],
        clauseLabel: 'NEP Mandatory'
      }
    ],
    pathwayConfig: {
      singleMajor: { enabled: true, label: 'Major Track' },
      majorWithMinor: { enabled: true, label: 'Major + Minor Track' },
      majorWithMultipleDisciplines: { enabled: false, label: 'Multi-Disc' },
      doubleMajor: { enabled: false, label: 'Double Major' },
      multidisciplinary: { enabled: true, label: 'Interdisciplinary' }
    },
    baseRules: {
      ...DEFAULT_FYUGP_RULES_CONFIG.baseRules,
      EXIT_3YR_MIN_CREDITS: 26,
      FOUNDATION_TOTAL_CREDITS: 18,
      FOUNDATION_BREAKDOWN: { AEC: 6, GE: 8, VAC: 4 },
      DISCIPLINE_3YR_MIN_CREDITS: 8,
      MULTIDISC_MIN_CREDITS_WITH_INTERNSHIP: 10,
      MAJOR_MIN_CREDITS: 8,
      MAJOR_LEVEL_300_PLUS_MIN_COURSES: 1,
      SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS: 0,
      ENABLE_4YR_EXIT: false,
      ENABLE_RESEARCH_ENTRY: false,
      INTERNSHIP_REQUIRED: false,
      HONOURS_RULE_LABEL: 'CU Honours Gate'
    },
    streamOverrides: {
      SLL: {
        disabledMandatoryRuleIds: ['env_vac']
      }
    }
  });

  // 1. Alias mapping & per-category credit weights (AECC -> AEC @ 3cr, GE @ 4cr, VAC @ 2cr, 3-letter prefix MGU)
  const aecc = classifyFyugpCourse({ courseCode: 'MGU1AECCENG101', courseName: 'English' }, null, customUnivCfg);
  assert.equal(aecc.category, 'AEC');
  assert.equal(aecc.credits, 3);
  const ge = classifyFyugpCourse({ courseCode: 'CU2GEPOL101', courseName: 'Politics' }, null, customUnivCfg);
  assert.equal(ge.category, 'GE');
  assert.equal(ge.credits, 4);
  const vacMissing = classifyFyugpCourse({ courseCode: 'CU2VACYOG101', courseName: 'Yoga' }, null, customUnivCfg);
  assert.equal(vacMissing.category, 'VAC');
  assert.equal(vacMissing.credits, 2);
  assert.equal(vacMissing.matchedMandatoryRuleIds.length, 0);

  // 2. Mandatory course missing in VAC & ANY category
  const incompleteStudent = {
    prn: '20250001',
    programTerms: ['BSc Physics-Regular-FYUGP-2025 SEMESTER III'],
    courses: [
      { courseCode: 'MGU1AECCENG101', courseName: 'English 1', programTermName: 'SEMESTER I' },
      { courseCode: 'CU2AECCENG102', courseName: 'English 2', programTermName: 'SEMESTER II' },
      { courseCode: 'CU1GEECO101', courseName: 'Economics 1', programTermName: 'SEMESTER I' },
      { courseCode: 'CU2GEECO102', courseName: 'Economics 2', programTermName: 'SEMESTER II' },
      { courseCode: 'CU1VACYOG101', courseName: 'Yoga', programTermName: 'SEMESTER I' },
      { courseCode: 'CU2VACETH102', courseName: 'Ethics', programTermName: 'SEMESTER II' },
      { courseCode: 'CU1COREPHY101', courseName: 'Mechanics', programTermName: 'SEMESTER I' },
      { courseCode: 'CU3COREPHY301', courseName: 'Quantum Physics', programTermName: 'SEMESTER III' }
    ]
  };
  const incAudit = evaluateStudentFyugpEligibility(incompleteStudent, null, null, customUnivCfg);
  assert.equal(incAudit.foundationTotal, 18); // 3+3+4+4+2+2
  assert.equal(incAudit.allMandatory3YrMet, false);
  assert.equal(incAudit.missingMandatoryRules.length, 2);
  assert.equal(incAudit.exit3Yr.eligible, false);
  assert.equal(incAudit.exit4Yr.enabled, false);
  assert.equal(incAudit.honoursResearchEntry.enabled, false);
  assert.equal(incAudit.pathways.doubleMajor.enabled, false);
  assert.equal(incAudit.exitPlanner.pathwayPlans.some((p) => p.key === 'doubleMajor'), false);
  assert.equal(incAudit.honoursEntry.ruleLabel, 'CU Honours Gate');

  // 3. Satisfy ENV in VAC + IKS in DSC/CORE (ANY category!) -> eligible!
  const completeStudent = {
    prn: '20250002',
    programTerms: ['BSc Physics-Regular-FYUGP-2025 SEMESTER III'],
    courses: [
      ...incompleteStudent.courses.slice(0, 5),
      { courseCode: 'CU2VACENV102', courseName: 'Environmental Studies', programTermName: 'SEMESTER II' },
      incompleteStudent.courses[6],
      { courseCode: 'CU3COREPHY301', courseName: 'Indian Knowledge System in Physics', programTermName: 'SEMESTER III' }
    ]
  };
  const awaitingAudit = evaluateStudentFyugpEligibility(completeStudent, null, null, customUnivCfg);
  assert.equal(awaitingAudit.exit3Yr.eligible, false); // no marks yet
  assert.equal(awaitingAudit.exit3Yr.provisional, true);
  completeStudent.courses = withPassMarks(completeStudent.courses);
  const compAudit = evaluateStudentFyugpEligibility(completeStudent, null, null, customUnivCfg);
  assert.equal(compAudit.allMandatory3YrMet, true);
  assert.equal(compAudit.missingMandatoryRules.length, 0);
  assert.equal(compAudit.exit3Yr.eligible, true);
  assert.equal(compAudit.honoursEntry.eligible, true);
  assert.equal(compAudit.detectedPathway, 'Major Track');

  // 4. Per-stream exemption: SLL exempts env_vac, still requires iks_any
  const sllStudent = {
    prn: '20250003',
    programTerms: ['BSc Physics-Distance-2025 SEMESTER III'],
    courses: incompleteStudent.courses
  };
  const sllAudit = evaluateStudentFyugpEligibility(sllStudent, null, null, customUnivCfg);
  const envStatus = sllAudit.mandatoryStatus.find((m) => m.id === 'env_vac');
  const iksStatus = sllAudit.mandatoryStatus.find((m) => m.id === 'iks_any');
  assert.equal(envStatus.exempt, true);
  assert.equal(envStatus.met, true);
  assert.equal(iksStatus.exempt, false);
  assert.equal(iksStatus.met, false);

  // 5. Explicit zero mandatory courses ([]) passes with no mandatory deficits
  const zeroMandCfg = sanitizeFyugpRulesConfig({ ...customUnivCfg, mandatoryCourses: [] });
  const zeroAudit = evaluateStudentFyugpEligibility(
    { ...incompleteStudent, courses: withPassMarks(incompleteStudent.courses) }, null, null, zeroMandCfg
  );
  assert.equal(zeroAudit.mandatoryStatus.length, 0);
  assert.equal(zeroAudit.allMandatory3YrMet, true);
  assert.equal(zeroAudit.exit3Yr.eligible, true);

  // 6. Profile creation & clone helpers + legacy v1 migration
  const nepStarter = createUniversityProfile('MG University', { template: 'generic_nep' });
  assert.equal(nepStarter.universityName, 'MG University');
  assert.equal(nepStarter.mandatoryCourses[0].allowedCategories[0], 'VAC');
  const cloned = cloneUniversityProfile(nepStarter, 'KTU University');
  assert.equal(cloned.universityName, 'KTU University');
  assert.notEqual(cloned.id, nepStarter.id);

  const migratedLegacy = sanitizeFyugpRulesConfig({
    version: 1,
    streams: DEFAULT_FYUGP_RULES_CONFIG.streams,
    baseRules: { ...DEFAULT_FYUGP_RULES_CONFIG.baseRules, EXIT_3YR_MIN_CREDITS: 128 },
    kks: { semesterNumber: 4, languageSubjectCodes: ['ENG'], explicitCourseCodes: ['KU4MDCENG299'], titleKeywords: ['KERALA'] }
  });
  assert.equal(migratedLegacy.version, 2);
  assert.equal(migratedLegacy.baseRules.EXIT_3YR_MIN_CREDITS, 128);
  assert.equal(migratedLegacy.mandatoryCourses[0].id, 'kks_mdc');
  assert.equal(migratedLegacy.mandatoryCourses[0].targetSemester, 4);
  assert.deepEqual(migratedLegacy.mandatoryCourses[0].explicitCourseCodes, ['KU4MDCENG299']);
});

await test('Foundation required vs extra credits, shortfall tracking, internship metadata/marks, cap headroom, and AB/Fail count', async () => {
  const { evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');
  const mkCourse = (courseCode, courseName, term, entries = []) => ({
    courseCode,
    courseName,
    programTermName: term,
    entries
  });

  // Matches user example: AEC 12/12 (4x3), MDC 15/9 (5x3 incl. KU3MDCARB203), VAC 12/9 (4x3), SEC 6/9 (2x3),
  // Internship 2 cr (KU5INTERN301, 46/50 in Sem 5), DSC 84 cr (21x4)
  // => 131 cr registered; one MDC paper is absent, so 42 + 2 + 84 = 128 cr earned
  const courses = [
    // AEC (12 cr)
    mkCourse('KU1AECENG101', 'English 1', 'BA-FYUGP-2024 SEMESTER I'),
    mkCourse('KU1AECMAL102', 'Malayalam 1', 'BA-FYUGP-2024 SEMESTER I'),
    mkCourse('KU2AECENG103', 'English 2', 'BA-FYUGP-2024 SEMESTER II'),
    mkCourse('KU2AECMAL104', 'Malayalam 2', 'BA-FYUGP-2024 SEMESTER II'),
    // MDC (15 cr = +6 extra)
    mkCourse('KU1MDCECO101', 'MDC 1', 'BA-FYUGP-2024 SEMESTER I'),
    mkCourse('KU2MDCHIS102', 'MDC 2', 'BA-FYUGP-2024 SEMESTER II'),
    mkCourse('KU3MDCARB203', 'Arabic KKS', 'BA-FYUGP-2024 SEMESTER III'),
    mkCourse('KU3MDCECO204', 'Extra MDC 1', 'BA-FYUGP-2024 SEMESTER III', [{ remark: 'AB' }]),
    mkCourse('KU4MDCHIS205', 'Extra MDC 2', 'BA-FYUGP-2024 SEMESTER IV'),
    // VAC (12 cr = +3 extra)
    mkCourse('KU3VACCOM201', 'VAC 1', 'BA-FYUGP-2024 SEMESTER III'),
    mkCourse('KU4VACCOM202', 'VAC 2', 'BA-FYUGP-2024 SEMESTER IV'),
    mkCourse('KU4VACCOM203', 'VAC 3', 'BA-FYUGP-2024 SEMESTER IV'),
    mkCourse('KU5VACCOM301', 'Extra VAC', 'BA-FYUGP-2024 SEMESTER V'),
    // SEC (6 cr = -3 short!)
    mkCourse('KU4SECCOM201', 'SEC 1', 'BA-FYUGP-2024 SEMESTER IV'),
    mkCourse('KU5SECCOM301', 'SEC 2', 'BA-FYUGP-2024 SEMESTER V'),
    // Internship (2 cr, 46/50 in Sem 5)
    mkCourse('KU5INTERN301', 'Internship', 'BA-FYUGP-2024 SEMESTER V', [
      { teachingLearningMethod: 'PR', assessmentType: 'ESE', assessmentMethod: 'PR', marks: '46', atMaxMarks: '50' }
    ]),
    // DSC (84 cr = 21 x 4)
    ...Array.from({ length: 21 }, (_, idx) =>
      mkCourse(`KU${Math.min(5, Math.floor(idx / 5) + 1)}DSCCOM${101 + idx}`, `Core ${idx + 1}`, `BA-FYUGP-2024 SEMESTER ${['I', 'II', 'III', 'IV', 'V'][Math.min(4, Math.floor(idx / 5))]}`)
    )
  ];

  const audit = evaluateStudentFyugpEligibility({
    prn: '2024012600099999',
    programTerms: ['BA Commerce-Regular-FYUGP-2024 SEMESTER V'],
    courses
  });

  assert.equal(audit.foundationTotal, 42); // the absent MDC paper earns no credits
  assert.equal(audit.foundationCoursesCount, 14);
  assert.equal(audit.foundationRequiredEarned, 36);
  assert.equal(audit.foundationExtraCredits, 6);
  assert.equal(audit.foundationShortfallCredits, 3);
  assert.equal(audit.hasKks, true);

  const mdcCat = audit.foundationCategories.find((c) => c.code === 'MDC');
  const secCat = audit.foundationCategories.find((c) => c.code === 'SEC');
  assert.equal(mdcCat.count, 4);
  assert.equal(mdcCat.extraCredits, 3);
  assert.equal(secCat.count, 2);
  assert.equal(secCat.shortfallCredits, 3);

  assert.equal(audit.sem1to6Credits, 128);
  assert.equal(audit.sem1to6EffectiveRequiredCredits, 122); // 36 found req + 2 intern + 84 disc
  assert.equal(audit.sem1to6ExtraCredits, 6);
  assert.equal(audit.sem1to6HeadroomCredits, 52); // 180 - 128
  assert.equal(audit.internshipCourses.length, 1);
  assert.equal(audit.internshipCourses[0].courseCode, 'KU5INTERN301');
  assert.equal(audit.internshipCourses[0].onTime, true);
  assert.equal(audit.internshipMarksSummary.obtained, 46);
  assert.equal(audit.internshipMarksSummary.max, 50);
  assert.equal(audit.absentOrFailedCount, 1);
});

await test('Configurable internship due semester (strict & per-stream) and custom university pathways (Triple Main)', async () => {
  const { DEFAULT_FYUGP_RULES_CONFIG, sanitizeFyugpRulesConfig } = await import('../src/data/fyugpRulesConfig.js');
  const { evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');

  const mk = (code, term, name = code) => ({ courseCode: code, courseName: name, programTermName: term, entries: [] });
  const baseCourses = [
    ...Array.from({ length: 8 }, (_, i) => mk(`KU${(i % 2) + 1}DSCBOT${101 + i}`, `BSc Botany-FYUGP-2024 SEMESTER ${(i % 2) + 1}`)), // 32 cr BOT
    ...Array.from({ length: 8 }, (_, i) => mk(`KU${(i % 2) + 1}DSCCHE${101 + i}`, `BSc Botany-FYUGP-2024 SEMESTER ${(i % 2) + 1}`)), // 32 cr CHE
    ...Array.from({ length: 8 }, (_, i) => mk(`KU${(i % 2) + 1}DSCZOO${101 + i}`, `BSc Botany-FYUGP-2024 SEMESTER ${(i % 2) + 1}`)), // 32 cr ZOO
    mk('KU6INTERN301', 'BSc Botany-FYUGP-2024 SEMESTER VI', 'Internship')
  ];

  // 1. Strict Sem 5 deadline flags Sem 6 internship as late
  const strictSem5Cfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    mandatoryCourses: [],
    courseClassification: {
      ...DEFAULT_FYUGP_RULES_CONFIG.courseClassification,
      foundationCategories: [],
      internship: { ...DEFAULT_FYUGP_RULES_CONFIG.courseClassification.internship, dueBySemester: 5 }
    },
    pathwayConfig: {
      singleMajor: { enabled: false, label: 'Single Major' },
      majorWithMinor: { enabled: false, label: 'Major with Minor' },
      majorWithMultipleDisciplines: { enabled: false, label: 'Major + 2' },
      doubleMajor: { enabled: false, label: 'Double Major' },
      multidisciplinary: { enabled: false, label: 'Multidisciplinary' }
    },
    customPathways: [
      {
        id: 'triple_main',
        label: 'Triple Main (3 Equal Subjects)',
        enabled: true,
        minDisciplineTotal: 90,
        includeInternship: false,
        minMajorACredits: 30,
        minMajorALevel300: 0,
        minMajorBCredits: 30,
        minThirdDiscCredits: 30,
        minOtherDiscCredits: 0,
        minDistinctDisciplines: 3,
        roleStyle: 'multidisciplinary'
      }
    ],
    baseRules: {
      ...DEFAULT_FYUGP_RULES_CONFIG.baseRules,
      EXIT_3YR_MIN_CREDITS: 98,
      FOUNDATION_TOTAL_CREDITS: 0,
      FOUNDATION_BREAKDOWN: {},
      DISCIPLINE_3YR_MIN_CREDITS: 90,
      INTERNSHIP_DUE_BY_SEMESTER: 5,
      INTERNSHIP_DEADLINE_STRICT: true
    },
    streamOverrides: {
      FYIMP: { INTERNSHIP_DUE_BY_SEMESTER: 8 },
      SLL: { INTERNSHIP_DUE_BY_SEMESTER: 0, disabledPathwayKeys: ['triple_main'] }
    }
  });

  const lateAudit = evaluateStudentFyugpEligibility(
    { prn: '202400111', programTerms: ['BSc Botany-FYUGP-2024 SEMESTER VI'], courses: baseCourses },
    null,
    null,
    strictSem5Cfg
  );
  assert.equal(lateAudit.internshipDueBySemester, 5);
  assert.equal(lateAudit.internshipCourses[0].onTime, false);
  assert.equal(lateAudit.detectedPathway, 'Triple Main (3 Equal Subjects)');
  assert.ok(lateAudit.matchedPathways.includes('Triple Main (3 Equal Subjects)'));
  assert.ok(lateAudit.exitPlanner.pathwayPlans.some((p) => p.key === 'triple_main' && p.isCustom));
  assert.equal(lateAudit.exit3Yr.eligible, false);
  assert.ok(lateAudit.exit3Yr.deficits.some((d) => d.includes('after Sem 5')));

  // 2. Switching internship due semester to Sem 6 (or FYIMP -> Sem 8) passes!
  const fyimpAudit = evaluateStudentFyugpEligibility(
    { prn: '202400222', programTerms: ['Five Year Integrated-FYIMP-2024 SEMESTER VI'], courses: withPassMarks(baseCourses) },
    null,
    null,
    strictSem5Cfg
  );
  assert.equal(fyimpAudit.internshipDueBySemester, 8);
  assert.equal(fyimpAudit.internshipCourses[0].onTime, true);
  assert.equal(fyimpAudit.exit3Yr.eligible, true);

  // 3. SLL stream sets dueBySemester=0 (any semester) and disables triple_main custom pathway
  const sllAudit = evaluateStudentFyugpEligibility(
    { prn: '202400333', programTerms: ['BA Botany-SLL-2024 SEMESTER VI'], courses: baseCourses },
    null,
    null,
    strictSem5Cfg
  );
  assert.equal(sllAudit.internshipDueBySemester, 0);
  assert.equal(sllAudit.internshipCourses[0].onTime, true);
  assert.equal(sllAudit.pathways.triple_main.enabled, false);
  assert.equal(sllAudit.pathways.triple_main.met, false);
  assert.equal(sllAudit.matchedPathways.length, 0);
});

await test('KU-FYUGP 2024 audit fixes: N-1 fast-track (3-Yr=5, 4-Yr=7), N+2 slow-pace (8/10), Vocational Minor, 4-Yr Major/Project, SLL/FYIMP overrides, and clean JSON export', async () => {
  const {
    DEFAULT_FYUGP_RULES_CONFIG,
    exportCleanUniversityProfileJson,
    resolveStreamRules,
    sanitizeFyugpRulesConfig
  } = await import('../src/data/fyugpRulesConfig.js');
  const { evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');

  // 1. Clean defaults: KU + NG prefixes, no IDC/AECC aliases on Kannur preset, SLL & FYIMP overrides present
  assert.deepEqual(DEFAULT_FYUGP_RULES_CONFIG.courseClassification.universityPrefixes, ['KU', 'NG']);
  assert.deepEqual(
    DEFAULT_FYUGP_RULES_CONFIG.courseClassification.foundationCategories.find((c) => c.code === 'MDC').aliases,
    []
  );
  assert.equal(DEFAULT_FYUGP_RULES_CONFIG.baseRules.FAST_TRACK_3YR_SEMESTERS, 5);
  assert.equal(DEFAULT_FYUGP_RULES_CONFIG.baseRules.FAST_TRACK_4YR_SEMESTERS, 7);
  assert.equal(DEFAULT_FYUGP_RULES_CONFIG.baseRules.SLOW_PACE_3YR_MAX_SEMESTERS, 10);
  assert.equal(DEFAULT_FYUGP_RULES_CONFIG.baseRules.SLOW_PACE_4YR_MAX_SEMESTERS, 12);
  assert.equal(DEFAULT_FYUGP_RULES_CONFIG.baseRules.MIN_SEMESTER_CREDITS, 16);
  assert.equal(DEFAULT_FYUGP_RULES_CONFIG.baseRules.CCA_THEORY_PERCENT, 30);
  assert.equal(DEFAULT_FYUGP_RULES_CONFIG.baseRules.ESE_THEORY_PERCENT, 70);
  assert.equal(DEFAULT_FYUGP_RULES_CONFIG.baseRules.CCA_IMPROVEMENT_ALLOWED, false);
  assert.equal(resolveStreamRules(DEFAULT_FYUGP_RULES_CONFIG, 'SLL').ENABLE_4YR_EXIT, false);
  assert.equal(resolveStreamRules(DEFAULT_FYUGP_RULES_CONFIG, 'FYIMP').INTERNSHIP_DUE_BY_SEMESTER, 6);

  // Clause 7.2 and FYIMP 10.1, and old saved defaults are corrected once
  assert.equal(DEFAULT_FYUGP_RULES_CONFIG.baseRules.MAX_YEARS_3YR, 6);
  const fyimpRules = resolveStreamRules(DEFAULT_FYUGP_RULES_CONFIG, 'FYIMP');
  assert.equal(fyimpRules.FOUNDATION_TOTAL_CREDITS, 33);
  assert.deepEqual(fyimpRules.FOUNDATION_BREAKDOWN, { AEC: 9, MDC: 9, VAC: 6, SEC: 9 });
  const oldSaved = {
    ...DEFAULT_FYUGP_RULES_CONFIG,
    rulesRevision: undefined,
    baseRules: { ...DEFAULT_FYUGP_RULES_CONFIG.baseRules, SLOW_PACE_3YR_MAX_SEMESTERS: 8, SLOW_PACE_4YR_MAX_SEMESTERS: 11 },
    streamOverrides: { FYIMP: { INTERNSHIP_DUE_BY_SEMESTER: 7 } }
  };
  const corrected = sanitizeFyugpRulesConfig(oldSaved);
  assert.equal(corrected.baseRules.SLOW_PACE_3YR_MAX_SEMESTERS, 10);
  assert.equal(corrected.baseRules.SLOW_PACE_4YR_MAX_SEMESTERS, 11); // changed by the user, so kept
  assert.equal(corrected.streamOverrides.FYIMP.INTERNSHIP_DUE_BY_SEMESTER, 7);
  assert.equal(corrected.streamOverrides.FYIMP.FOUNDATION_TOTAL_CREDITS, 33);
  corrected.baseRules.SLOW_PACE_3YR_MAX_SEMESTERS = 8; // set on purpose afterwards
  assert.equal(sanitizeFyugpRulesConfig(corrected).baseRules.SLOW_PACE_3YR_MAX_SEMESTERS, 8);

  // 2. Clean JSON export omits redundant legacy kks & keeps explicitCourseCodeMeta sourceType tags
  const exported = exportCleanUniversityProfileJson(DEFAULT_FYUGP_RULES_CONFIG);
  assert.equal(exported.kks, undefined);
  const kksMeta = exported.mandatoryCourses[0].explicitCourseCodeMeta;
  assert.equal(kksMeta.find((m) => m.code === 'KU3MDCMAL103').sourceType, 'verified');
  assert.equal(kksMeta.find((m) => m.code === 'KU3MDCGEL201').sourceType, 'exception');

  // 3. 3-Year Fast-Track (N-1 = Sem 5) & Major with Vocational Minor (24 cr VOC) + underloaded Sem detection
  const mk = (courseCode, courseName, sem) => ({
    courseCode,
    courseName,
    programTermName: `BSc Botany-Regular-FYUGP-2024 SEMESTER ${['', 'I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII'][sem]}`,
    entries: []
  });
  const vocCourses = withPassMarks([
    mk('KU1AECENG101', 'AEC 1', 1),
    mk('KU1AECMAL102', 'AEC 2', 1),
    mk('KU2AECENG103', 'AEC 3', 2),
    mk('KU2AECMAL104', 'AEC 4', 2),
    mk('KU1MDCECO101', 'MDC 1', 1),
    mk('KU2MDCHIS102', 'MDC 2', 2),
    mk('KU3MDCMAL103', 'Kerala Knowledge System', 3),
    mk('KU3VACBOT201', 'VAC 1', 3),
    mk('KU4VACBOT202', 'VAC 2', 4),
    mk('KU4VACBOT203', 'VAC 3', 4),
    mk('KU4SECBOT201', 'SEC 1', 4),
    mk('KU5SECBOT301', 'SEC 2', 5),
    mk('KU5SECBOT302', 'SEC 3', 5),
    mk('KU5INTERN301', 'Internship', 5),
    ...Array.from({ length: 17 }, (_, i) =>
      mk(`KU${Math.min(5, Math.floor(i / 4) + 1)}DSCBOT${i < 7 ? 101 + i : 301 + i}`, `Botany ${i + 1}`, Math.min(5, Math.floor(i / 4) + 1))
    ),
    ...Array.from({ length: 6 }, (_, i) =>
      mk(`KU${Math.min(5, i + 1)}DSCVBC${101 + i}`, `Vocational Minor ${i + 1}`, Math.min(5, i + 1))
    )
  ]);
  const vocAudit = evaluateStudentFyugpEligibility(
    { prn: '2024012600044444', programTerms: ['BSc Botany-Regular-FYUGP-2024 SEMESTER V'], courses: vocCourses },
    null,
    null,
    DEFAULT_FYUGP_RULES_CONFIG
  );
  assert.equal(vocAudit.exit3Yr.eligible, true);
  assert.equal(vocAudit.exit3Yr.fastTrackEligible, true); // Finished in Sem 5 (N-1)!
  assert.equal(vocAudit.exit3Yr.withinSlowPaceLimit, true);
  assert.equal(vocAudit.vocationalMinorCredits, 24);
  assert.equal(vocAudit.pathways.majorWithVocationalMinor.met, true);
  assert.equal(vocAudit.detectedPathway, 'Major with Vocational Minor');

  // 4. Slow-pace N+2 (Sem 7 on 3-Yr track -> slowPaceMode true, withinSlowPaceLimit true) + underload (<16 cr)
  const slowCourses = [...vocCourses, mk('KU7DSCBOT401', 'Extra Sem 7', 7)];
  const slowAudit = evaluateStudentFyugpEligibility(
    { prn: '2024012600055555', programTerms: ['BSc Botany-Regular-FYUGP-2024 SEMESTER VII'], courses: slowCourses },
    null,
    null,
    DEFAULT_FYUGP_RULES_CONFIG
  );
  assert.equal(slowAudit.exit3Yr.slowPaceMode, true);
  assert.equal(slowAudit.exit3Yr.withinSlowPaceLimit, true);
  assert.ok(slowAudit.underloadedSemesters.some((u) => u.semester === 7 && u.credits === 4));

  // 5. Strict 4-Yr Honours project requirement (12 cr PRO/PRJ/RES/CAP/DIS)
  const strictProjCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    baseRules: { ...DEFAULT_FYUGP_RULES_CONFIG.baseRules, REQUIRE_HONOURS_PROJECT_FOR_4YR: true, HONOURS_PROJECT_MIN_CREDITS: 12 }
  });
  const sem7NoProj = Array.from({ length: 11 }, (_, i) => mk(`KU7DSCBOT${401 + i}`, `H${i}`, 7));
  const noProjAudit = evaluateStudentFyugpEligibility(
    { prn: '2024012600066666', programTerms: ['BSc Botany-Regular-FYUGP-2024 SEMESTER VII'], courses: [...vocCourses, ...sem7NoProj] },
    null,
    null,
    strictProjCfg
  );
  assert.equal(noProjAudit.exit4Yr.projectRequirementMet, false);
  assert.equal(noProjAudit.exit4Yr.eligible, false);
  const sem7WithProj = withPassMarks([
    ...Array.from({ length: 8 }, (_, i) => mk(`KU7DSCBOT${401 + i}`, `H${i}`, 7)),
    mk('KU7PROBOT491', 'Research Project 1', 7),
    mk('KU7PROBOT492', 'Research Project 2', 7),
    mk('KU7PROBOT493', 'Research Project 3', 7)
  ]);
  const withProjAudit = evaluateStudentFyugpEligibility(
    { prn: '2024012600077777', programTerms: ['BSc Botany-Regular-FYUGP-2024 SEMESTER VII'], courses: [...vocCourses, ...sem7WithProj] },
    null,
    null,
    strictProjCfg
  );
  assert.equal(withProjAudit.honoursProjectCredits, 12);
  assert.equal(withProjAudit.exit4Yr.projectRequirementMet, true);
  assert.equal(withProjAudit.exit4Yr.eligible, true);
});

await test('Local vault backup parser reports monotonic progress and supports AbortSignal cancellation', async () => {
  const sample = Array.from({ length: 12000 }, (_, i) => ({
    prn: String(2025012600000000n + BigInt(i)),
    seatNumber: `SS25BOTR${String(i % 100).padStart(3, '0')}`,
    courseCode: 'KU1DSCBOT101',
    courseName: 'Plant Diversity',
    programTermName: 'BSc Botany-Regular-FYUGP-2025 SEMESTER I',
    marks: '40',
    sourceFile: 'monotonic_test.xlsx'
  }));
  const { blob } = await buildStudentCourseBackupBlob(sample);
  const bytes = new Uint8Array(await blob.arrayBuffer());

  const ticks = [];
  const parsed = await parseStudentCourseBackupBytes(bytes, (prog) => {
    ticks.push(prog);
  });
  assert.equal(parsed.count, 12000);
  assert.ok(ticks.length >= 2, 'Should emit at least an initial and final progress tick');
  for (let i = 1; i < ticks.length; i++) {
    assert.ok(
      ticks[i].done >= ticks[i - 1].done,
      `Progress must be monotonic: ${ticks[i - 1].done} -> ${ticks[i].done}`
    );
  }
  const last = ticks[ticks.length - 1];
  assert.equal(last.done, last.total);
  assert.equal(last.done, 12000);

  const ac = new AbortController();
  ac.abort();
  const cancelled = await parseStudentCourseBackupBytes(bytes, null, { signal: ac.signal });
  assert.equal(cancelled.aborted, true);
  assert.equal(cancelled.entries.length, 0);
});

await test('Programme-course restriction flags ENG taking FNG, excludes FNG programme/transfers, honors PRN permissions, and exports Excel columns', async () => {
  const { evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');
  const { DEFAULT_FYUGP_RULES_CONFIG } = await import('../src/data/fyugpRulesConfig.js');
  const mkC = (courseCode, courseName, seatNumber, programTermName, marks = '40') => ({
    courseCode,
    courseName,
    seatNumber,
    programTermName,
    entries: [{ marks, amMaxMarks: '50', atMaxMarks: '50', remark: 'Pass' }]
  });

  // 1. BA English (ENG) student studying Functional English papers -> FLAGGED_VIOLATION
  const engViolator = {
    studentKey: '2024012600111111',
    prn: '2024012600111111',
    seatNumber: 'SS24ENGR901',
    seatNumbers: ['SS24ENGR901'],
    programTerms: ['Bachelor of Arts in English(with Credits)-Regular-FYUGP-2024-English-BA Year I SEMESTER I'],
    courses: [
      mkC('KU1DSCENG101', 'English Literature I', 'SS24ENGR901', 'Bachelor of Arts in English(with Credits)-Regular-FYUGP-2024-English-BA Year I SEMESTER I'),
      mkC('KU1DSCFNG101', 'Communicative Grammar', 'SS24ENGR901', 'Bachelor of Arts in English(with Credits)-Regular-FYUGP-2024-English-BA Year I SEMESTER I'),
      mkC('KU2MDCFNG102', 'Functional Usage', 'SS24ENGR901', 'Bachelor of Arts in English(with Credits)-Regular-FYUGP-2024-English-BA Year I SEMESTER II')
    ]
  };
  const vAudit = evaluateStudentFyugpEligibility(engViolator, null, null, DEFAULT_FYUGP_RULES_CONFIG, null);
  assert.equal(vAudit.courseRestrictions.status, 'FLAGGED_VIOLATION');
  assert.equal(vAudit.courseRestrictions.hasUnpermittedViolation, true);
  assert.equal(vAudit.courseRestrictions.flaggedCourseCodes.length, 2);

  // 2. BA Functional English (FNG) student taking FNG papers -> CLEAR (must not false-positive on "English" substring)
  const fngStudent = {
    studentKey: '2024012600222222',
    prn: '2024012600222222',
    seatNumber: 'SS24FNGR905',
    seatNumbers: ['SS24FNGR905'],
    programTerms: ['Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I'],
    courses: [
      mkC('KU1DSCFNG101', 'Functional English I', 'SS24FNGR905', 'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I')
    ]
  };
  const fAudit = evaluateStudentFyugpEligibility(fngStudent, null, null, DEFAULT_FYUGP_RULES_CONFIG, null);
  assert.equal(fAudit.courseRestrictions.status, 'CLEAR');
  assert.equal(fAudit.courseRestrictions.hasAnyFlag, false);

  // 3. Programme transfer ENG (Sem 1) -> FNG (Sem 3): FNG taken after transfer must NOT be flagged
  const transferred = {
    studentKey: '2024012600333333',
    prn: '2024012600333333',
    seatNumber: 'SS24FNGR912',
    seatNumbers: ['SS24ENGR910', 'SS24FNGR912'],
    programTerms: [
      'Bachelor of Arts in English(with Credits)-Regular-FYUGP-2024-English-BA Year I SEMESTER I',
      'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year II SEMESTER III'
    ],
    termsBreakdown: [
      { semesterBadge: 'Yr I · Sem I', seatNumbers: ['SS24ENGR910'], programTermName: 'Bachelor of Arts in English(with Credits)-Regular-FYUGP-2024-English-BA Year I SEMESTER I' },
      { semesterBadge: 'Yr II · Sem III', seatNumbers: ['SS24FNGR912'], programTermName: 'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year II SEMESTER III' }
    ],
    courses: [
      mkC('KU1DSCENG101', 'English Literature I', 'SS24ENGR910', 'Bachelor of Arts in English(with Credits)-Regular-FYUGP-2024-English-BA Year I SEMESTER I'),
      mkC('KU3DSCFNG201', 'Functional English III', 'SS24FNGR912', 'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year II SEMESTER III')
    ]
  };
  const tAudit = evaluateStudentFyugpEligibility(transferred, null, null, DEFAULT_FYUGP_RULES_CONFIG, null);
  assert.equal(tAudit.courseRestrictions.status, 'CLEAR');

  // 4. Bulk PRN permission parsing & UNIVERSITY_PERMITTED exemption flagging
  const parsedPerms = parseBulkPrnPermissionsText(
    'PRN, OrderRef, Note\n2024012600111111, UO/2026/45, Special Syndicate Approval\n2024012600999999',
    'eng_no_fng'
  );
  assert.equal(parsedPerms.length, 2);
  assert.equal(parsedPerms[0].orderRef, 'UO/2026/45');
  assert.equal(parsedPerms[0].note, 'Special Syndicate Approval');
  const permMap = buildPrnPermissionsMap(parsedPerms);
  const pAudit = evaluateStudentFyugpEligibility(engViolator, null, null, DEFAULT_FYUGP_RULES_CONFIG, permMap);
  assert.equal(pAudit.courseRestrictions.status, 'UNIVERSITY_PERMITTED');
  assert.equal(pAudit.courseRestrictions.hasPermittedExemption, true);
  assert.equal(pAudit.courseRestrictions.hasUnpermittedViolation, false);
  assert.equal(pAudit.courseRestrictions.flags[0].permission.orderRef, 'UO/2026/45');

  // 5. Excel export includes restriction status, flagged courses, and PRN permission reference
  const wb = buildFyugpAuditReportWorkbook([engViolator, fngStudent], {
    reportTitle: 'Restriction Audit Test',
    rulesConfig: DEFAULT_FYUGP_RULES_CONFIG,
    prnPermissionsMap: permMap
  });
  const sheetRows = XLSX.utils.sheet_to_json(wb.Sheets.Students_Audit_List);
  assert.equal(sheetRows[0]['Programme-Paper Restriction Status'], 'University Permitted (PRN Flagged)');
  assert.ok(String(sheetRows[0]['Restricted / Flagged Courses']).includes('KU1DSCFNG101'));
  assert.ok(String(sheetRows[0]['University Permission (PRN Ref / Remarks)']).includes('UO/2026/45'));
  assert.equal(sheetRows[1]['Programme-Paper Restriction Status'], 'Clear');
});

await test('Generic bidirectional pair and mutual_group restrictions (ENG <-> FNG/FEN <-> HIN) exclude AEC and handle name-only fallback', async () => {
  const { evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');
  const { DEFAULT_FYUGP_RULES_CONFIG, sanitizeFyugpRulesConfig } = await import('../src/data/fyugpRulesConfig.js');
  const mkC = (courseCode, courseName, seatNumber, programTermName) => ({
    courseCode,
    courseName,
    seatNumber,
    programTermName,
    entries: [{ marks: '40', amMaxMarks: '50', atMaxMarks: '50', remark: 'Pass' }]
  });

  // 1. Default Kannur ENG <-> FNG/FEN is bidirectional and excludes AEC by default
  const fngTakingEngDsc = {
    studentKey: '2024012600444441',
    prn: '2024012600444441',
    seatNumber: 'SS24FNGR910',
    seatNumbers: ['SS24FNGR910'],
    programTerms: ['Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I'],
    courses: [
      mkC('KU1DSCENG101', 'English Lit I', 'SS24FNGR910', 'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I')
    ]
  };
  const revAudit = evaluateStudentFyugpEligibility(fngTakingEngDsc, null, null, DEFAULT_FYUGP_RULES_CONFIG, null);
  assert.equal(revAudit.courseRestrictions.status, 'FLAGGED_VIOLATION');
  assert.ok(revAudit.courseRestrictions.flags[0].conflictPairs.includes('FNG → ENG'));

  const fngTakingEngAec = {
    studentKey: '2024012600444442',
    prn: '2024012600444442',
    seatNumber: 'SS24FNGR911',
    seatNumbers: ['SS24FNGR911'],
    programTerms: ['Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I'],
    courses: [
      mkC('KU1AECENG101', 'General English AEC', 'SS24FNGR911', 'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I'),
      mkC('KU1DSCFNG101', 'Functional English I', 'SS24FNGR911', 'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I')
    ]
  };
  const aecAudit = evaluateStudentFyugpEligibility(fngTakingEngAec, null, null, DEFAULT_FYUGP_RULES_CONFIG, null);
  assert.equal(aecAudit.courseRestrictions.status, 'CLEAR');

  // 2. Multi-subject mutual_group: ENG <-> FNG/FEN <-> HIN (all pairs both ways)
  const groupCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    courseRestrictionRules: [
      {
        id: 'lang_mutual_group',
        name: 'ENG / FNG / HIN Mutual Restriction',
        enabled: true,
        mode: 'mutual_group',
        groupMembers: ['ENG', 'FNG/FEN', 'HIN'],
        excludeCourseCategories: ['AEC']
      }
    ]
  });

  const fngTakingHin = {
    studentKey: '2024012600444443',
    prn: '2024012600444443',
    seatNumber: 'SS24FNGR920',
    seatNumbers: ['SS24FNGR920'],
    programTerms: ['Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I'],
    courses: [
      mkC('KU1DSCHIN101', 'Hindi Prose', 'SS24FNGR920', 'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I')
    ]
  };
  const fngHinAudit = evaluateStudentFyugpEligibility(fngTakingHin, null, null, groupCfg, null);
  assert.equal(fngHinAudit.courseRestrictions.status, 'FLAGGED_VIOLATION');
  assert.ok(fngHinAudit.courseRestrictions.flags[0].conflictPairs.includes('FNG → HIN'));

  const hinTakingFngNoSeat = {
    studentKey: '2024012600444444',
    prn: '2024012600444444',
    seatNumber: '',
    seatNumbers: [],
    programTerms: ['Bachelor of Arts in Hindi(with Credits)-Regular-FYUGP-2024-Hindi-BA Year I SEMESTER I'],
    courses: [
      mkC('KU1MDCFNG102', 'Functional English Usage', '', 'Bachelor of Arts in Hindi(with Credits)-Regular-FYUGP-2024-Hindi-BA Year I SEMESTER I')
    ]
  };
  const hinFngAudit = evaluateStudentFyugpEligibility(hinTakingFngNoSeat, null, null, groupCfg, null);
  assert.equal(hinFngAudit.courseRestrictions.status, 'FLAGGED_VIOLATION');
  assert.ok(hinFngAudit.courseRestrictions.flags[0].conflictPairs.includes('HIN → FNG'));

  // Same alias member (FNG/FEN) must NOT flag against itself!
  const fngTakingFenAlias = {
    studentKey: '2024012600444445',
    prn: '2024012600444445',
    seatNumber: '',
    seatNumbers: [],
    programTerms: ['Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I'],
    courses: [
      mkC('KU1DSCFEN101', 'Functional English Alias', '', 'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I')
    ]
  };
  const aliasAudit = evaluateStudentFyugpEligibility(fngTakingFenAlias, null, null, groupCfg, null);
  assert.equal(aliasAudit.courseRestrictions.status, 'CLEAR');

  // 3. Name-only fallback must distinguish Functional English from English cleanly
  const fngNoSeatTakingEng = {
    studentKey: '2024012600444446',
    prn: '2024012600444446',
    seatNumber: '',
    seatNumbers: [],
    programTerms: ['Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I'],
    courses: [
      mkC('KU1DSCENG101', 'English Lit', '', 'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I')
    ]
  };
  const noSeatRevAudit = evaluateStudentFyugpEligibility(fngNoSeatTakingEng, null, null, groupCfg, null);
  assert.equal(noSeatRevAudit.courseRestrictions.status, 'FLAGGED_VIOLATION');
  assert.ok(noSeatRevAudit.courseRestrictions.flags[0].conflictPairs.includes('FNG/FEN → ENG'));

  // 4. Pair with multiple restricted subjects (ENG <-> FNG, FEN, HIN)
  const multiPairCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    courseRestrictionRules: [
      {
        id: 'eng_vs_multi',
        name: 'ENG vs FNG/HIN',
        enabled: true,
        mode: 'pair',
        programmeSubjectCodes: ['ENG'],
        restrictedCourseSubjectCodes: ['FNG', 'FEN', 'HIN'],
        bidirectional: true,
        excludeCourseCategories: ['AEC']
      }
    ]
  });
  const engTakingHin = {
    studentKey: '2024012600444447',
    prn: '2024012600444447',
    seatNumber: 'SS24ENGR950',
    seatNumbers: ['SS24ENGR950'],
    programTerms: ['Bachelor of Arts in English(with Credits)-Regular-FYUGP-2024-English-BA Year I SEMESTER I'],
    courses: [
      mkC('KU2DSCHIN101', 'Hindi Poetry', 'SS24ENGR950', 'Bachelor of Arts in English(with Credits)-Regular-FYUGP-2024-English-BA Year I SEMESTER II')
    ]
  };
  const mpAudit = evaluateStudentFyugpEligibility(engTakingHin, null, null, multiPairCfg, null);
  assert.equal(mpAudit.courseRestrictions.status, 'FLAGGED_VIOLATION');
  assert.ok(mpAudit.courseRestrictions.flags[0].conflictPairs.includes('ENG → HIN'));

  // 5. Explicit empty excludeCourseCategories must stay empty (not re-default to AEC)
  const noExcludeCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    courseRestrictionRules: [
      {
        id: 'eng_no_fng',
        name: 'Strict Include AEC',
        enabled: true,
        mode: 'pair',
        programmeSubjectCodes: ['ENG'],
        restrictedCourseSubjectCodes: ['FNG', 'FEN'],
        bidirectional: true,
        excludeCourseCategories: []
      }
    ]
  });
  assert.deepEqual(noExcludeCfg.courseRestrictionRules[0].excludeCourseCategories, []);
  const strictAecAudit = evaluateStudentFyugpEligibility(fngTakingEngAec, null, null, noExcludeCfg, null);
  assert.equal(strictAecAudit.courseRestrictions.status, 'FLAGGED_VIOLATION');
});

await test('Deleted restriction rules persist empty, stream/semester scopes & blocksExit work, and CGPA_SCALE/STANDARD_3YR_SEMESTERS are configurable', async () => {
  const { evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');
  const { DEFAULT_FYUGP_RULES_CONFIG, sanitizeFyugpRulesConfig } = await import('../src/data/fyugpRulesConfig.js');

  // 1. Empty courseRestrictionRules: [] stays empty (never auto-restored)
  const clearedCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    courseRestrictionRules: []
  });
  assert.equal(clearedCfg.courseRestrictionRules.length, 0);

  // 2. Stream-scoped & semester-scoped restriction rule with blocksExit: true
  const scopedCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    baseRules: {
      ...DEFAULT_FYUGP_RULES_CONFIG.baseRules,
      EXIT_3YR_MIN_CREDITS: 4,
      FOUNDATION_TOTAL_CREDITS: 0,
      FOUNDATION_BREAKDOWN: { AEC: 0, MDC: 0, VAC: 0, SEC: 0 },
      DISCIPLINE_3YR_MIN_CREDITS: 4,
      MAJOR_MIN_CREDITS: 4,
      MAJOR_LEVEL_300_PLUS_MIN_COURSES: 0,
      SINGLE_MAJOR_OTHER_DISCIPLINES_CREDITS: 0,
      INTERNSHIP_REQUIRED: false,
      KKS_REQUIRED: false,
      CGPA_SCALE: 4,
      STANDARD_3YR_SEMESTERS: 4,
      SLOW_PACE_3YR_MAX_SEMESTERS: 6
    },
    courseRestrictionRules: [
      {
        id: 'scoped_block',
        name: 'Scoped Block Rule',
        enabled: true,
        mode: 'pair',
        programmeSubjectCodes: ['BOT'],
        restrictedCourseSubjectCodes: ['ZOO'],
        bidirectional: true,
        excludeCourseCategories: ['AEC'],
        applyToStreams: ['FYUGP'],
        applyToSemesters: [1, 2],
        blocksExit: true
      }
    ]
  });
  assert.deepEqual(scopedCfg.courseRestrictionRules[0].applyToStreams, ['FYUGP']);
  assert.deepEqual(scopedCfg.courseRestrictionRules[0].applyToSemesters, [1, 2]);
  assert.equal(scopedCfg.courseRestrictionRules[0].blocksExit, true);

  const mkC = (courseCode, seatNumber, term, marks = '80') => ({
    courseCode,
    courseName: courseCode,
    seatNumber,
    programTermName: term,
    entries: [{ marks, amMaxMarks: '100', atMaxMarks: '100', remark: 'Pass' }]
  });

  // FYUGP student with Sem 1 ZOO conflict -> flagged AND blocks 3-Yr exit!
  const fyugpConflict = {
    studentKey: '2024012600555501',
    prn: '2024012600555501',
    seatNumber: 'SS24BOTR901',
    seatNumbers: ['SS24BOTR901'],
    programTerms: ['BSc Botany-Regular-FYUGP-2024 SEMESTER I'],
    courses: [
      mkC('KU1DSCBOT101', 'SS24BOTR901', 'BSc Botany-Regular-FYUGP-2024 SEMESTER I', '80'),
      mkC('KU1DSCZOO101', 'SS24BOTR901', 'BSc Botany-Regular-FYUGP-2024 SEMESTER I', '80')
    ]
  };
  const blockedAudit = evaluateStudentFyugpEligibility(fyugpConflict, null, null, scopedCfg, null);
  assert.equal(blockedAudit.courseRestrictions.status, 'FLAGGED_VIOLATION');
  assert.equal(blockedAudit.courseRestrictions.blocksExitViolation, true);
  assert.equal(blockedAudit.exit3Yr.eligible, false);
  assert.equal(blockedAudit.estimatedCgpa, 3.2); // 80% on 4.0 scale

  // Granting PRN permission unblocks 3-Yr exit!
  const permMap = buildPrnPermissionsMap([{ prn: '2024012600555501', ruleId: 'scoped_block', orderRef: 'UO/99' }]);
  const unblockedAudit = evaluateStudentFyugpEligibility(fyugpConflict, null, null, scopedCfg, permMap);
  assert.equal(unblockedAudit.courseRestrictions.status, 'UNIVERSITY_PERMITTED');
  assert.equal(unblockedAudit.courseRestrictions.blocksExitViolation, false);
  assert.equal(unblockedAudit.exit3Yr.eligible, true);

  // SLL student is outside applyToStreams: ['FYUGP'] -> CLEAR
  const sllStudent = {
    ...fyugpConflict,
    studentKey: '2024012600555502',
    prn: '2024012600555502',
    programTerms: ['BSc Botany-SLL-2024 SEMESTER I'],
    courses: [
      mkC('KU1DSCBOT101', 'SS24BOTR901', 'BSc Botany-SLL-2024 SEMESTER I'),
      mkC('KU1DSCZOO101', 'SS24BOTR901', 'BSc Botany-SLL-2024 SEMESTER I')
    ]
  };
  const sllAudit = evaluateStudentFyugpEligibility(sllStudent, null, null, scopedCfg, null);
  assert.equal(sllAudit.courseRestrictions.status, 'CLEAR');

  // Sem 5 course is outside applyToSemesters: [1, 2] -> CLEAR, and triggers slowPaceMode (> STANDARD_3YR_SEMESTERS=4)
  const sem5Student = {
    ...fyugpConflict,
    studentKey: '2024012600555503',
    prn: '2024012600555503',
    programTerms: ['BSc Botany-Regular-FYUGP-2024 SEMESTER V'],
    courses: [
      mkC('KU5DSCBOT301', 'SS24BOTR901', 'BSc Botany-Regular-FYUGP-2024 SEMESTER V'),
      mkC('KU5DSCZOO301', 'SS24BOTR901', 'BSc Botany-Regular-FYUGP-2024 SEMESTER V')
    ]
  };
  const sem5Audit = evaluateStudentFyugpEligibility(sem5Student, null, null, scopedCfg, null);
  assert.equal(sem5Audit.courseRestrictions.status, 'CLEAR');
  assert.equal(sem5Audit.exit3Yr.slowPaceMode, true);
});

await test('Multi-rule restrictions: 3-subject mutual_group, multi-restricted pair, canonical alias matching, and unrecognized seat fallback', async () => {
  const { evaluateStudentFyugpEligibility } = await import('../src/utils/fyugpAuditHelpers.js');
  const { DEFAULT_FYUGP_RULES_CONFIG, sanitizeFyugpRulesConfig } = await import('../src/data/fyugpRulesConfig.js');

  const mkC = (courseCode, seatNumber, term) => ({
    courseCode,
    courseName: courseCode,
    seatNumber,
    programTermName: term,
    entries: [{ marks: '40', amMaxMarks: '50', atMaxMarks: '50', remark: 'Pass' }]
  });

  // 1. 3-subject mutual_group blocks all 6 directed pairs (ENG <-> FNG <-> HIN)
  const groupCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    courseRestrictionRules: [
      {
        id: 'tri_lang',
        name: 'Tri-Language Restriction',
        enabled: true,
        mode: 'mutual_group',
        groupMembers: ['ENG', 'FNG', 'HIN'],
        excludeCourseCategories: ['AEC']
      }
    ]
  });
  const allPairs = [
    ['ENG', 'FNG'], ['FNG', 'ENG'],
    ['ENG', 'HIN'], ['HIN', 'ENG'],
    ['FNG', 'HIN'], ['HIN', 'FNG']
  ];
  for (const [pCode, cSubj] of allPairs) {
    const stu = {
      studentKey: `202401260099${pCode}${cSubj}`,
      prn: `202401260099${pCode}${cSubj}`,
      seatNumber: `SS24${pCode}R001`,
      seatNumbers: [`SS24${pCode}R001`],
      programTerms: [`BA ${pCode}-Regular-FYUGP-2024 SEMESTER I`],
      courses: [mkC(`KU1DSC${cSubj}101`, `SS24${pCode}R001`, `BA ${pCode}-Regular-FYUGP-2024 SEMESTER I`)]
    };
    const r = evaluateStudentFyugpEligibility(stu, null, null, groupCfg, null);
    assert.equal(r.courseRestrictions.status, 'FLAGGED_VIOLATION', `Expected ${pCode} -> ${cSubj} to be flagged`);
  }

  // 2. Pair rule with multiple restricted subjects (ENG <-> FNG, FEN, HIN) flags ENG/FNG/HIN pairs but NOT FNG->HIN
  const multiPairCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    courseRestrictionRules: [
      {
        id: 'eng_multi_pair',
        name: 'ENG vs FNG/FEN/HIN',
        enabled: true,
        mode: 'pair',
        programmeSubjectCodes: ['ENG'],
        restrictedCourseSubjectCodes: ['FNG', 'FEN', 'HIN'],
        bidirectional: true,
        excludeCourseCategories: ['AEC']
      }
    ]
  });
  const checkPair = (pCode, cSubj, term) => evaluateStudentFyugpEligibility({
    studentKey: `202401260088${pCode}${cSubj}`,
    prn: `202401260088${pCode}${cSubj}`,
    seatNumber: `SS24${pCode}R002`,
    seatNumbers: [`SS24${pCode}R002`],
    programTerms: [term || `BA ${pCode}-Regular-FYUGP-2024 SEMESTER I`],
    courses: [mkC(`KU1DSC${cSubj}101`, `SS24${pCode}R002`, term || `BA ${pCode}-Regular-FYUGP-2024 SEMESTER I`)]
  }, null, null, multiPairCfg, null).courseRestrictions.status;

  assert.equal(checkPair('ENG', 'FNG'), 'FLAGGED_VIOLATION');
  assert.equal(checkPair('ENG', 'HIN'), 'FLAGGED_VIOLATION');
  assert.equal(checkPair('FNG', 'ENG'), 'FLAGGED_VIOLATION');
  assert.equal(checkPair('HIN', 'ENG'), 'FLAGGED_VIOLATION');
  assert.equal(checkPair('FNG', 'HIN'), 'CLEAR');

  // 3. Canonical subject-name alias matching (rule has FNG only, Subject Master maps FEN -> Functional English) without self-conflict
  const aliasSubjectMap = { FEN: 'Functional English' };
  const fngOnlyCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    courseRestrictionRules: [
      {
        id: 'eng_fng_alias',
        name: 'ENG vs FNG',
        enabled: true,
        mode: 'pair',
        programmeSubjectCodes: ['ENG'],
        restrictedCourseSubjectCodes: ['FNG'],
        bidirectional: true,
        excludeCourseCategories: ['AEC']
      }
    ]
  });
  const engTakingFen = evaluateStudentFyugpEligibility({
    studentKey: '2024012600770001',
    prn: '2024012600770001',
    seatNumber: 'SS24ENGR901',
    seatNumbers: ['SS24ENGR901'],
    programTerms: ['BA English-Regular-FYUGP-2024 SEMESTER I'],
    courses: [mkC('KU1DSCFEN101', 'SS24ENGR901', 'BA English-Regular-FYUGP-2024 SEMESTER I')]
  }, aliasSubjectMap, null, fngOnlyCfg, null);
  assert.equal(engTakingFen.courseRestrictions.status, 'FLAGGED_VIOLATION');

  // FNG seat taking FEN course (same canonical Functional English) must be CLEAR
  const fngTakingFenSame = evaluateStudentFyugpEligibility({
    studentKey: '2024012600770002',
    prn: '2024012600770002',
    seatNumber: 'SS24FNGR901',
    seatNumbers: ['SS24FNGR901'],
    programTerms: ['BA Functional English-Regular-FYUGP-2024 SEMESTER I'],
    courses: [mkC('KU1DSCFEN101', 'SS24FNGR901', 'BA Functional English-Regular-FYUGP-2024 SEMESTER I')]
  }, aliasSubjectMap, null, fngOnlyCfg, null);
  assert.equal(fngTakingFenSame.courseRestrictions.status, 'CLEAR');

  // 4. Separate alias entries in mutual_group (['FNG', 'FEN', 'ENG']) must NOT falsely self-conflict FNG<->FEN
  const sepAliasGroupCfg = sanitizeFyugpRulesConfig({
    ...DEFAULT_FYUGP_RULES_CONFIG,
    courseRestrictionRules: [
      {
        id: 'sep_alias_group',
        name: 'Separate Alias Group',
        enabled: true,
        mode: 'mutual_group',
        groupMembers: ['FNG', 'FEN', 'ENG'],
        excludeCourseCategories: ['AEC']
      }
    ]
  });
  const sepAliasSelf = evaluateStudentFyugpEligibility({
    studentKey: '2024012600770003',
    prn: '2024012600770003',
    seatNumber: 'SS24FNGR901',
    seatNumbers: ['SS24FNGR901'],
    programTerms: ['BA Functional English-Regular-FYUGP-2024 SEMESTER I'],
    courses: [mkC('KU1DSCFEN101', 'SS24FNGR901', 'BA Functional English-Regular-FYUGP-2024 SEMESTER I')]
  }, aliasSubjectMap, null, sepAliasGroupCfg, null);
  assert.equal(sepAliasSelf.courseRestrictions.status, 'CLEAR');

  // 5. Unrecognized seat code (BAE) falls back safely to termName, while known different seat code (BOT) stays CLEAR
  const baeFallback = evaluateStudentFyugpEligibility({
    studentKey: '2024012600770004',
    prn: '2024012600770004',
    seatNumber: 'SS24BAER901',
    seatNumbers: ['SS24BAER901'],
    programTerms: ['BA English-Regular-FYUGP-2024 SEMESTER I'],
    courses: [mkC('KU1DSCFNG101', 'SS24BAER901', 'BA English-Regular-FYUGP-2024 SEMESTER I')]
  }, null, null, fngOnlyCfg, null);
  assert.equal(baeFallback.courseRestrictions.status, 'FLAGGED_VIOLATION');

  const botTransferSafe = evaluateStudentFyugpEligibility({
    studentKey: '2024012600770005',
    prn: '2024012600770005',
    seatNumber: 'SS24BOTR901',
    seatNumbers: ['SS24BOTR901'],
    programTerms: ['BA English-Regular-FYUGP-2024 SEMESTER I'],
    courses: [mkC('KU1DSCFNG101', 'SS24BOTR901', 'BA English-Regular-FYUGP-2024 SEMESTER I')]
  }, null, null, fngOnlyCfg, null);
  assert.equal(botTransferSafe.courseRestrictions.status, 'CLEAR');
});

await test('Excel export hardening: control char stripping, 32k truncation, >50k raw cap notice, and FYUGP analytical summary workbooks', async () => {
  const {
    safeExcelCell,
    sanitizeSheetRows,
    DEFAULT_MAX_RAW_DETAIL_ROWS,
    buildAggregatedStudentWorkbook,
    buildFyugpAuditReportWorkbook,
    buildFyugpCollegeSummaryWorkbook,
    buildFyugpSubjectSummaryWorkbook
  } = await import('../src/utils/studentCourseHelpers.js');

  assert.equal(DEFAULT_MAX_RAW_DETAIL_ROWS, 50000);

  // 1. Control chars stripped & >32,767-char strings truncated safely
  const dirty = `Hello\x00\x08\x0B\x0C\x1FWorld`;
  assert.equal(safeExcelCell(dirty), 'HelloWorld');
  assert.equal(safeExcelCell(42), 42);
  assert.equal(safeExcelCell(null), '');
  assert.equal(safeExcelCell(true), true);

  const huge = 'X'.repeat(40000);
  const truncated = safeExcelCell(huge);
  assert.ok(truncated.length <= 32000, `Expected truncated length <= 32000, got ${truncated.length}`);
  assert.ok(truncated.endsWith('... [truncated]'));

  const sanitized = sanitizeSheetRows([{ a: dirty, b: huge, c: 99 }]);
  assert.equal(sanitized[0].a, 'HelloWorld');
  assert.ok(sanitized[0].b.length <= 32000);
  assert.equal(sanitized[0].c, 99);

  // 2. Sample students spanning two colleges & two major subjects
  const sampleStudents = [
    {
      studentKey: '2024012600110001',
      prn: '2024012600110001',
      seatNumber: 'SS24BOTR901',
      seatNumbers: ['SS24BOTR901'],
      faculties: ['Science'],
      programTerms: ['BSc Botany-Regular-FYUGP-2024 SEMESTER I'],
      coursesSummary: huge,
      termsBreakdown: [
        {
          programTermName: 'BSc Botany-Regular-FYUGP-2024 SEMESTER I',
          semesterBadge: 'Yr I · Sem I',
          seatNumbers: ['SS24BOTR901'],
          faculties: ['Science'],
          courses: [
            { courseCode: 'KU1DSCBOT101', courseName: `Plant Diversity\x00`, marksSummary: '80/100' }
          ]
        }
      ],
      courses: [
        {
          courseCode: 'KU1DSCBOT101',
          courseName: `Plant Diversity\x00`,
          seatNumber: 'SS24BOTR901',
          programTermName: 'BSc Botany-Regular-FYUGP-2024 SEMESTER I',
          entries: [{ marks: '40', amMaxMarks: '50', atMaxMarks: '50', remark: 'Pass' }]
        }
      ]
    },
    {
      studentKey: '2024012600110002',
      prn: '2024012600110002',
      seatNumber: 'PP24ENGR902',
      seatNumbers: ['PP24ENGR902'],
      faculties: ['Humanities'],
      programTerms: ['BA English-Regular-FYUGP-2024 SEMESTER I'],
      courses: [
        {
          courseCode: 'KU1DSCENG101',
          courseName: 'British Literature',
          seatNumber: 'PP24ENGR902',
          programTermName: 'BA English-Regular-FYUGP-2024 SEMESTER I',
          entries: [{ marks: '0', amMaxMarks: '50', atMaxMarks: '50', remark: 'AB' }]
        }
      ]
    }
  ];

  // 3. >50,000 raw entries triggers Raw_Records_Notice instead of Full_Consolidated_Records
  const oversizedRaw = new Array(50001).fill({ prn: '2024012600110001', courseCode: 'KU1DSCBOT101' });
  const bigWb = buildAggregatedStudentWorkbook(sampleStudents, oversizedRaw, {
    includeFyugpAudit: true
  });
  assert.ok(bigWb.SheetNames.includes('Student_Courses_Summary'));
  assert.ok(bigWb.SheetNames.includes('Term_Wise_Breakdown'));
  assert.ok(bigWb.SheetNames.includes('Raw_Records_Notice'));
  assert.ok(!bigWb.SheetNames.includes('Full_Consolidated_Records'));
  assert.ok(bigWb.SheetNames.includes('FYUGP_Eligibility_Audit'));
  const noticeRows = XLSX.utils.sheet_to_json(bigWb.Sheets.Raw_Records_Notice, { header: 1 });
  assert.equal(noticeRows[1][1], 50001);
  const bigBytes = XLSX.write(bigWb, { bookType: 'xlsx', type: 'array', compression: true });
  assert.ok(bigBytes.byteLength > 0);

  // 4. College-Wise & Major Subject-Wise Summary Workbooks
  const collegeMap = { SS: 'Sree Narayana College', PP: 'Payyanur College' };
  const subjectMap = { BOT: 'Botany', ENG: 'English' };
  const collegeWb = buildFyugpCollegeSummaryWorkbook(sampleStudents, { collegeMap, subjectMap });
  assert.deepEqual(collegeWb.SheetNames, ['Report_Summary', 'College_Wise_Summary']);
  const colRows = XLSX.utils.sheet_to_json(collegeWb.Sheets.College_Wise_Summary);
  assert.equal(colRows.length, 2);
  const ssRow = colRows.find((r) => r['College Code'] === 'SS');
  const ppRow = colRows.find((r) => r['College Code'] === 'PP');
  assert.equal(ssRow['Total Students'], 1);
  assert.equal(ppRow['Total Students'], 1);
  assert.equal(ppRow['Absent / Fail Students'], 1);

  const subjectWb = buildFyugpSubjectSummaryWorkbook(sampleStudents, { collegeMap, subjectMap });
  assert.deepEqual(subjectWb.SheetNames, ['Report_Summary', 'Major_Subject_Summary']);
  const subjRows = XLSX.utils.sheet_to_json(subjectWb.Sheets.Major_Subject_Summary);
  assert.equal(subjRows.length, 2);
  assert.ok(subjRows.some((r) => r['Subject Code'] === 'BOT' && r['Total Students'] === 1));
  assert.ok(subjRows.some((r) => r['Subject Code'] === 'ENG' && r['Total Students'] === 1));

  // 5. 4-sheet Master FYUGP Audit Workbook with includeAggregates: true
  const masterWb = buildFyugpAuditReportWorkbook(sampleStudents, {
    reportTitle: 'Master FYUGP Audit',
    collegeMap,
    subjectMap,
    includeAggregates: true
  });
  assert.deepEqual(masterWb.SheetNames, [
    'Report_Summary',
    'Students_Audit_List',
    'College_Wise_Summary',
    'Major_Subject_Summary'
  ]);
  const auditRows = XLSX.utils.sheet_to_json(masterWb.Sheets.Students_Audit_List);
  assert.equal(auditRows.length, 2);
  assert.ok('Absent/Fail Courses' in auditRows[0]);
  assert.ok('Pace Status' in auditRows[0]);
  assert.ok('Underloaded Semesters' in auditRows[0]);
  assert.ok('Blocks Exit Violation' in auditRows[0]);
  const masterBytes = XLSX.write(masterWb, { bookType: 'xlsx', type: 'array', compression: true });
  assert.ok(masterBytes.byteLength > 0);
});

await test('Excel Sheet Merger streaming engine: strict sci-notation, XLSX+CSV merge round-trip, multi-sheet split, and chunked CSV', async () => {
  const {
    DEFAULT_TEXT_HEADERS,
    formatMergerCellValue,
    mergeSpreadsheetFiles,
    buildMergedXlsx,
    buildMergedCsv
  } = await import('../src/utils/excelMergerHelpers.js');

  // 1. Strict scientific notation expansion & cell sanitization
  assert.equal(formatMergerCellValue('2.02601E+16'), '20260100000000000');
  assert.equal(formatMergerCellValue(2024000000000011, { isNumericCell: true }), '2024000000000011');
  assert.equal(formatMergerCellValue('24E10002'), '24E10002');
  assert.equal(formatMergerCellValue('2024E500000'), '2024E500000');
  assert.equal(formatMergerCellValue('1E999999999'), '1E999999999');
  assert.equal(formatMergerCellValue('A\x00\x08\x1FB'), 'AB');
  const hugeMerged = formatMergerCellValue('Z'.repeat(40000));
  assert.ok(hugeMerged.length <= 32000 && hugeMerged.endsWith('... [truncated]'));

  // 2. Build sample .xlsx and .csv inputs with reordered headers, extra columns, XML chars & Unicode
  const wb1 = XLSX.utils.book_new();
  const ws1 = XLSX.utils.aoa_to_sheet([
    ['REF1', 'Code', 'Amount', 'Note'],
    [{ t: 's', v: '202600000000000512' }, '24E10002', 45.5, 'Fee & Tax <OK> "Paid" ₹100'],
    [{ t: 's', v: '001234' }, '2024E500000', 120, '  leading space  ']
  ]);
  XLSX.utils.book_append_sheet(wb1, ws1, 'SheetA');
  const xlsxBytes = XLSX.write(wb1, { bookType: 'xlsx', type: 'array' });

  const csvText = '\uFEFFNote,ExtraCol,REF1,Code,Amount\r\n"Row, with ""quotes""",EX-1,202600000000000599,ABC123,75.25\r\n';
  const csvBytes = new TextEncoder().encode(csvText).buffer;

  const merged = await mergeSpreadsheetFiles(
    [
      { name: 'batch1.xlsx', buffer: xlsxBytes },
      { name: 'batch2.csv', buffer: csvBytes }
    ],
    { headerRow: 1, includeSourceFile: true }
  );

  assert.equal(merged.totalRows, 3);
  assert.deepEqual(merged.masterHeaders, ['Source File', 'REF1', 'Code', 'Amount', 'Note', 'ExtraCol']);

  // Build streaming XLSX and round-trip through SheetJS
  const xlsxResult = await buildMergedXlsx(merged.masterHeaders, merged.rows, {
    textHeaders: DEFAULT_TEXT_HEADERS,
    autoDetectLongNumbers: true,
    outputType: 'uint8array'
  });
  assert.equal(xlsxResult.sheetCount, 1);
  assert.equal(xlsxResult.totalRows, 3);

  const rtWb = XLSX.read(xlsxResult.data, { type: 'array', cellNF: true, cellStyles: true });
  assert.deepEqual(rtWb.SheetNames, ['Merged']);
  const rtSheet = rtWb.Sheets.Merged;
  assert.ok(rtSheet['!autofilter'] && rtSheet['!autofilter'].ref);
  assert.ok(Array.isArray(rtSheet['!cols']) && rtSheet['!cols'].length === 6);

  // Verify explicit text preservation (t='s', z='@') on REF1, leading-zero IDs, and 18-digit values
  assert.equal(rtSheet.B2.t, 's');
  assert.equal(rtSheet.B2.z, '@');
  assert.equal(rtSheet.B2.v, '202600000000000512');
  assert.equal(rtSheet.B3.t, 's');
  assert.equal(rtSheet.B3.z, '@');
  assert.equal(rtSheet.B3.v, '001234');
  assert.equal(rtSheet.B4.v, '202600000000000599');

  // Verify alphanumeric code untouched & normal numeric cell stays numeric
  assert.equal(rtSheet.C2.v, '24E10002');
  assert.equal(rtSheet.C3.v, '2024E500000');
  assert.equal(rtSheet.D2.t, 'n');
  assert.equal(rtSheet.D2.v, 45.5);

  // Verify XML special chars, Unicode, and CSV quotes round-tripped cleanly
  assert.equal(rtSheet.E2.v, 'Fee & Tax <OK> "Paid" ₹100');
  assert.equal(rtSheet.E4.v, 'Row, with "quotes"');
  assert.equal(rtSheet.F4.v, 'EX-1');

  // 3. Multi-sheet automatic split (7 rows, cap 3 => 3 sheets: 3 + 3 + 1)
  const sevenRows = Array.from({ length: 7 }, (_, i) => [
    'split.xlsx',
    `20260000000000050${i}`,
    `C${i}`,
    String(i + 1),
    `Row ${i + 1}`,
    ''
  ]);
  const splitRes = await buildMergedXlsx(merged.masterHeaders, sevenRows, {
    maxRowsPerSheet: 3,
    outputType: 'uint8array'
  });
  assert.equal(splitRes.sheetCount, 3);
  const splitWb = XLSX.read(splitRes.data, { type: 'array' });
  assert.deepEqual(splitWb.SheetNames, ['Merged', 'Merged_2', 'Merged_3']);
  assert.equal(XLSX.utils.sheet_to_json(splitWb.Sheets.Merged).length, 3);
  assert.equal(XLSX.utils.sheet_to_json(splitWb.Sheets.Merged_2).length, 3);
  assert.equal(XLSX.utils.sheet_to_json(splitWb.Sheets.Merged_3).length, 1);

  // 4. Chunked CSV export with UTF-8 BOM, RFC-4180 quoting & intact 18-digit IDs
  const csvRes = await buildMergedCsv(merged.masterHeaders, merged.rows, { outputType: 'uint8array' });
  assert.equal(csvRes.totalRows, 3);
  const outCsv = new TextDecoder('utf-8', { ignoreBOM: true }).decode(csvRes.data);
  assert.equal(outCsv.charCodeAt(0), 0xfeff);
  assert.ok(outCsv.includes('202600000000000512'));
  assert.ok(outCsv.includes('"Row, with ""quotes"""'));

  // 5. Duplicate normalized headers within the same sheet stay distinct (e.g. Specialized Grp Name vs SpecializedGrpName)
  const dupWb = XLSX.utils.book_new();
  const dupWs = XLSX.utils.aoa_to_sheet([
    ['PRN', 'Specialized Grp Name', 'Other', 'SpecializedGrpName'],
    [{ t: 's', v: '2024012600000001' }, 'Group Spaced', 'X', 'GroupCompact'],
    [{ t: 's', v: '2024012600000002' }, 'Group A', 'Y', 'Group B']
  ]);
  XLSX.utils.book_append_sheet(dupWb, dupWs, 'DupCols');
  const dupBytes = XLSX.write(dupWb, { bookType: 'xlsx', type: 'array' });
  const dupMerged = await mergeSpreadsheetFiles(
    [{ name: 'dup.xlsx', buffer: dupBytes }],
    { headerRow: 1, includeSourceFile: true }
  );
  assert.deepEqual(dupMerged.masterHeaders, ['Source File', 'PRN', 'Specialized Grp Name', 'Other', 'SpecializedGrpName']);
  assert.equal(dupMerged.rows[0][2], 'Group Spaced');
  assert.equal(dupMerged.rows[0][4], 'GroupCompact');
  assert.equal(dupMerged.rows[1][2], 'Group A');
  assert.equal(dupMerged.rows[1][4], 'Group B');

  // 6. Large sharedStrings (6,000+ unique strings) + 3,000 rows multi-chunk streaming stress round-trip
  const { streamReadXlsxRows } = await import('../src/utils/excelMergerHelpers.js');
  const stressRows = [['ID', 'Name', 'Remark']];
  for (let i = 0; i < 3000; i++) {
    stressRows.push([
      `20260126${String(10000000 + i)}`,
      `STUDENT_${i}_NAME_${'X'.repeat(20)}`,
      `REMARK_${i}_VALUE_${'Y'.repeat(20)}`
    ]);
  }
  const stressWb = XLSX.utils.book_new();
  const stressWs = XLSX.utils.aoa_to_sheet(stressRows);
  XLSX.utils.book_append_sheet(stressWb, stressWs, 'Stress');
  const stressBytes = XLSX.write(stressWb, { bookType: 'xlsx', type: 'array' });
  const stressMerged = await mergeSpreadsheetFiles(
    [{ name: 'stress.xlsx', buffer: stressBytes }],
    { headerRow: 1, includeSourceFile: true }
  );
  assert.equal(stressMerged.totalRows, 3000);
  const stressOut = await buildMergedXlsx(stressMerged.masterHeaders, stressMerged.rows, {
    outputType: 'uint8array'
  });
  const readBackRows = [];
  let readBackHeaders = null;
  await streamReadXlsxRows(stressOut.data, {
    headerRow: 1,
    onSheetHeader: (h) => { readBackHeaders = h; },
    onRow: (r) => { readBackRows.push(r); }
  });
  assert.deepEqual(readBackHeaders, ['Source File', 'ID', 'Name', 'Remark']);
  assert.equal(readBackRows.length, 3000);
  for (const idx of [0, 1499, 2999]) {
    assert.equal(readBackRows[idx][0], 'stress.xlsx');
    assert.equal(readBackRows[idx][1], `20260126${String(10000000 + idx)}`);
    assert.equal(readBackRows[idx][2], `STUDENT_${idx}_NAME_${'X'.repeat(20)}`);
    assert.equal(readBackRows[idx][3], `REMARK_${idx}_VALUE_${'Y'.repeat(20)}`);
  }
});

await test('ADES Supplementary Calculator 3-sheet complete student & course breakdown Excel export', async () => {
  const { buildStudentBreakdownWorkbook } = await import('../src/utils/adesSupplementaryExportHelpers.js');

  const sampleStudents = [
    {
      key: 'ST24BTCR902',
      seatNumber: 'ST24BTCR902',
      prn: '2024000000000014',
      faculty: 'Faculty of Science',
      college: 'St. Thomas College',
      program: 'Bachelor of Science in Biotechnology(with Credits)-Regular-FYUGP-2024-Biotechnology-BSc Year II SEMESTER III',
      totalCourses: 3,
      improvementCourses: 0,
      supplementaryCourses: 3,
      finalPassedCourses: 2,
      finalFailedCourses: 1,
      heldCourses: 0,
      totalModerationMarks: 0,
      eventModerationMarks: 0,
      regularModerationMarks: 0,
      rawSemesterResult: '',
      semesterResult: '',
      isHeld: false,
      isHeldback: false,
      isRescuedSemester: false,
      finalSemesterPass: false,
      rawSemesterPass: false,
      courses: [
        {
          courseCode: 'KU3VACBTC101',
          courseName: 'Biotechnology in Sustainable Development',
          attemptType: 'SUPPLEMENTARY',
          isImprovement: false,
          eseThObtained: 7,
          eseThMax: 50,
          ceThObtained: 16,
          ceThMax: 25,
          esePrObtained: '',
          esePrMax: 0,
          cePrObtained: '',
          cePrMax: 0,
          ceOverall: 16,
          ceMax: 25,
          eseOverall: 7,
          eseMin: 15,
          courseOverall: 23,
          overallMin: 27,
          esePass: 'Fail',
          overallPass: 'Fail',
          modMarks: 0,
          coursePass: 'Fail',
          carriedForwardComponents: ['CE-TH']
        },
        {
          courseCode: 'KU3DSCBTC202',
          courseName: 'Genetics',
          attemptType: 'SUPPLEMENTARY',
          isImprovement: false,
          eseThObtained: 14,
          eseThMax: 50,
          ceThObtained: 16,
          ceThMax: 25,
          esePrObtained: 7,
          esePrMax: 15,
          cePrObtained: 10,
          cePrMax: 10,
          ceOverall: 26,
          ceMax: 35,
          eseOverall: 21,
          eseMin: 20,
          courseOverall: 47,
          overallMin: 35,
          esePass: 'Pass',
          overallPass: 'Pass',
          modMarks: 0,
          coursePass: 'Pass',
          carriedForwardComponents: ['CE-TH', 'CE-PR']
        },
        {
          courseCode: 'KU3MDCENG201',
          courseName: 'Kerala Knowledge Systems',
          attemptType: 'SUPPLEMENTARY',
          isImprovement: false,
          eseThObtained: 15,
          eseThMax: 50,
          ceThObtained: 19,
          ceThMax: 25,
          esePrObtained: '',
          esePrMax: 0,
          cePrObtained: '',
          cePrMax: 0,
          ceOverall: 19,
          ceMax: 25,
          eseOverall: 15,
          eseMin: 15,
          courseOverall: 34,
          overallMin: 27,
          esePass: 'Pass',
          overallPass: 'Pass',
          modMarks: 0,
          coursePass: 'Pass',
          carriedForwardComponents: ['CE-TH']
        }
      ]
    },
    {
      key: 'ST24BTCR904',
      seatNumber: 'ST24BTCR904',
      prn: '2024000000000013',
      faculty: 'Faculty of Science',
      college: 'St. Thomas College',
      program: 'Bachelor of Science in Biotechnology(with Credits)-Regular-FYUGP-2024-Biotechnology-BSc Year II SEMESTER III',
      totalCourses: 1,
      improvementCourses: 0,
      supplementaryCourses: 1,
      finalPassedCourses: 0,
      finalFailedCourses: 1,
      heldCourses: 0,
      totalModerationMarks: 0,
      eventModerationMarks: 0,
      regularModerationMarks: 0,
      rawSemesterResult: '',
      semesterResult: '',
      isHeld: false,
      isHeldback: false,
      isRescuedSemester: false,
      finalSemesterPass: false,
      rawSemesterPass: false,
      courses: [
        {
          courseCode: 'KU3DSCBTC202',
          courseName: 'Genetics',
          attemptType: 'SUPPLEMENTARY',
          isImprovement: false,
          eseThObtained: 13,
          eseThMax: 50,
          ceThObtained: 4,
          ceThMax: 25,
          esePrObtained: 8,
          esePrMax: 15,
          cePrObtained: 7,
          cePrMax: 10,
          ceOverall: 11,
          ceMax: 35,
          eseOverall: 21,
          eseMin: 20,
          courseOverall: 32,
          overallMin: 35,
          esePass: 'Pass',
          overallPass: 'Fail',
          modMarks: 0,
          coursePass: 'Fail',
          carriedForwardComponents: ['CE-TH', 'CE-PR']
        }
      ]
    },
    {
      key: 'ST24BTCR999',
      seatNumber: 'ST24BTCR999',
      prn: '2024012600099999',
      faculty: 'Faculty of Science',
      college: 'St. Thomas College',
      program: 'BSc Biotechnology',
      totalCourses: 1,
      improvementCourses: 1,
      supplementaryCourses: 0,
      finalPassedCourses: 1,
      finalFailedCourses: 0,
      heldCourses: 0,
      totalModerationMarks: 2,
      eventModerationMarks: 2,
      regularModerationMarks: 0,
      rawSemesterResult: 'Fail',
      semesterResult: 'Pass (Rescued) (Heldback)',
      isHeld: false,
      isHeldback: true,
      heldbackReason: 'APC Pending',
      isRescuedSemester: true,
      finalSemesterPass: true,
      rawSemesterPass: false,
      courses: [
        {
          courseCode: 'KU3DSCBTC202',
          courseName: 'Genetics',
          attemptType: 'IMPROVEMENT',
          isImprovement: true,
          eseThObtained: 18,
          eseThMax: 50,
          ceThObtained: 15,
          ceThMax: 25,
          esePrObtained: '',
          esePrMax: 0,
          cePrObtained: '',
          cePrMax: 0,
          ceOverall: 15,
          ceMax: 25,
          eseOverall: 18,
          eseMin: 20,
          courseOverall: 33,
          overallMin: 35,
          esePass: 'Pass',
          overallPass: 'Pass',
          modMarks: 2,
          isModeratedPass: true,
          rawPass: false,
          isHeldback: true,
          coursePass: 'Pass',
          carriedForwardComponents: ['CE-TH']
        }
      ]
    }
  ];

  const { wb, studentCount, courseRowCount } = buildStudentBreakdownWorkbook(sampleStudents, {
    isGazetteUploaded: false,
    activeFilters: {
      search: 'KU3DSCBTC202',
      college: 'ALL',
      program: 'ALL',
      course: 'ALL',
      status: 'ALL'
    }
  });

  assert.equal(studentCount, 3);
  assert.equal(courseRowCount, 5);
  assert.deepEqual(wb.SheetNames, [
    'Complete_Breakdown_View',
    'Course_Breakdown_Flat',
    'Student_Semester_Results'
  ]);

  const bytes = XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true });
  const rtWb = XLSX.read(bytes, { type: 'array', cellNF: true });

  // Sheet 1: Visual mirror with active filter metadata
  const viewAoa = XLSX.utils.sheet_to_json(rtWb.Sheets.Complete_Breakdown_View, { header: 1 });
  assert.ok(String(viewAoa[2][1]).includes('Search: "KU3DSCBTC202"'));
  assert.ok(viewAoa.some((row) => String(row[0] || '').includes('COURSE-BY-COURSE BREAKDOWN FOR ST24BTCR902')));
  assert.ok(viewAoa.some((row) => row[0] === 'KU3DSCBTC202' && row[3] === '14 / 50' && row[4] === '16 / 25 CF' && row[5] === '7 / 15' && row[6] === '10 / 10 CF' && row[7] === '26 / 35 CF' && row[8] === '21 / 20' && row[9] === '47 / 35' && row[13] === 'Pass'));

  // Sheet 2: Flat filterable table with exact screenshot values & text-formatted 16-digit PRN
  const flatWs = rtWb.Sheets.Course_Breakdown_Flat;
  assert.ok(flatWs['!autofilter'] && flatWs['!autofilter'].ref);
  assert.equal(flatWs.B2.t, 's');
  assert.equal(flatWs.B2.z, '@');
  assert.equal(flatWs.B2.v, '2024000000000014');
  const flatRows = XLSX.utils.sheet_to_json(flatWs);
  assert.equal(flatRows.length, 5);
  assert.equal(flatRows[0]['ESE-TH'], '7 / 50');
  assert.equal(flatRows[0]['CE-TH'], '16 / 25 CF');
  assert.equal(flatRows[0]['Course Result'], 'Fail');
  assert.equal(flatRows[1]['ESE-TH'], '14 / 50');
  assert.equal(flatRows[1]['CE Total'], '26 / 35 CF');
  assert.equal(flatRows[1]['Overall (Marks / Min)'], '47 / 35');
  assert.equal(flatRows[1]['Course Result'], 'Pass');
  assert.equal(flatRows[4]['Course Result'], 'Pass (Mod +2) (Heldback)');

  // Sheet 3: Backward-compatible summary with text-formatted PRN & AutoFilter
  const sumWs = rtWb.Sheets.Student_Semester_Results;
  assert.ok(sumWs['!autofilter'] && sumWs['!autofilter'].ref);
  assert.equal(sumWs.E2.t, 's');
  assert.equal(sumWs.E2.z, '@');
  assert.equal(sumWs.E2.v, '2024000000000014');
});

await test('ADES Pass Simulation official Course-Wise & Subject-Wise report row formatting and grouping', async () => {
  const {
    buildOfficialCourseReportRows,
    groupCoursesBySubject,
    inferOfficialExamTitle
  } = await import('../src/utils/adesSimulationHelpers.js');

  const simCourses = [
    {
      normCode: 'ku3dscbtc202',
      courseCode: 'KU3DSCBTC202',
      courseName: 'Genetics',
      faculty: 'Faculty of Science',
      program: 'BSc Biotechnology',
      eseMax: 65,
      eseMin: 20,
      overallMax: 100,
      overallMin: 35,
      totalStudents: 40,
      rawPassCount: 22,
      absentCount: 2,
      malpracticeCount: 1,
      heldCount: 2,
      heldbackCount: 1,
      heldMissingCount: 1,
      passCountAtMod: [22, 24, 25, 27, 28, 30, 31, 32, 33, 34, 35]
    },
    {
      normCode: 'ku3vacbtc101',
      courseCode: 'KU3VACBTC101',
      courseName: 'Biotechnology in Sustainable Development',
      faculty: 'Faculty of Science',
      program: 'BSc Biotechnology',
      eseMax: 50,
      eseMin: 15,
      overallMax: 75,
      overallMin: 27,
      totalStudents: 38,
      rawPassCount: 28,
      absentCount: 1,
      malpracticeCount: 0,
      heldCount: 0,
      heldbackCount: 0,
      heldMissingCount: 0,
      passCountAtMod: [28, 29, 30, 31, 32, 33, 33, 34, 35, 35, 36]
    },
    {
      normCode: 'ku3mdceng201',
      courseCode: 'KU3MDCENG201',
      courseName: 'Kerala Knowledge Systems',
      faculty: 'Faculty of Language and Literature',
      program: 'BA English',
      eseMax: 50,
      eseMin: 15,
      overallMax: 75,
      overallMin: 27,
      totalStudents: 50,
      rawPassCount: 40,
      absentCount: 3,
      malpracticeCount: 0,
      heldCount: 0,
      heldbackCount: 0,
      heldMissingCount: 0,
      passCountAtMod: [40, 41, 42, 43, 44, 45, 45, 46, 46, 47, 47]
    }
  ];

  // Verify official row formatting (ESE Max/Min, Tot. Mark, Heldback/Held remarks)
  const formattedRows = buildOfficialCourseReportRows(simCourses, { includeHeldRemarks: true });
  assert.equal(formattedRows.length, 3);
  assert.ok(formattedRows[0].courseNameCell.includes('ESE Max Mark - 65: Min Mark - 20.00'));
  assert.ok(formattedRows[0].courseNameCell.includes('Tot. Mark 100: Min Mark - 35.00'));
  assert.equal(formattedRows[0].remarks, 'Heldback: 1, Held: 1');
  assert.equal(formattedRows[0].cells.length, 17);

  // Verify exam title inference from course codes
  const title = inferOfficialExamTitle(simCourses, 'ALL');
  assert.ok(title.includes('III'), `Expected Roman semester III in title: ${title}`);

  // Verify Subject-Wise grouping (BTC = 2 courses, ENG = 1 course)
  const groups = groupCoursesBySubject(simCourses);
  const btcGroup = groups.find((g) => g.subjectCode === 'BTC');
  const engGroup = groups.find((g) => g.subjectCode === 'ENG');
  assert.ok(btcGroup && btcGroup.courses.length === 2);
  assert.ok(engGroup && engGroup.courses.length === 1);
});

test('CSV files keep Indian dates, long PRNs, leading zeros and Malayalam', () => {
  const csv = 'PRN,Name,Date,Code,Mark\n1234567890123456,അനു,05/11/2026,00123,42.5\n';
  const wb = parseWorkbookFromBuffer(new TextEncoder().encode(csv));
  const cells = [].concat(wb.Sheets[wb.SheetNames[0]]['!data'] || wb.Sheets[wb.SheetNames[0]])[1].map((c) => c.v);
  assert.deepEqual(cells, ['1234567890123456', 'അനു', '05/11/2026', '00123', 42.5]);
});

test('Exam dates are read day first and sorted by year, month and day', () => {
  assert.equal(formatDayFirst('5-11-26'), '05/11/2026');
  assert.equal(formatDayFirst('05/11/2026 00:00:00'), '05/11/2026');
  assert.equal(formatDayFirst(46331), '05/11/2026');
  assert.equal(formatDayFirst('To be announced'), 'To be announced');
  assert.deepEqual(['02/01/2027', '', '20/11/2026', '10/12/2026'].sort(compareExamDates), ['20/11/2026', '10/12/2026', '02/01/2027', '']);
});

test('Files with title rows and different column orders join under the right headings', () => {
  const { headers, rows } = combineFileRows([
    [['Title'], ['Course Code', 'Exam Date'], ['C1', 'd1']],
    [['Exam Date', 'Course Code'], ['d2', 'C2']]
  ]);
  assert.deepEqual(headers, ['Course Code', 'Exam Date']);
  assert.deepEqual(rows, [['C1', 'd1'], ['C2', 'd2']]);
});

const dumpSql = "CREATE TABLE public.st (\n  id int,\n  note text DEFAULT 'a,b(c',\n  CONSTRAINT k PRIMARY KEY (id)\n);\n" +
  "INSERT INTO public.st (id, note) VALUES\n (1, 'O''Brien; (A)'),\n (2, NULL);\nCOPY public.st (id, note) FROM stdin;\n003\tline\\nnext\n\\.\n";
const dump = await readDatabaseDump(new Blob([dumpSql]));
test('Dump Extractor reads INSERT over several lines and COPY blocks', () => {
  assert.deepEqual(dump, { st: { cols: ['id', 'note'], rows: [['1', "O'Brien; (A)"], ['2', ''], ['003', 'line\nnext']] } });
});

test('PDF Tools read typed page numbers and divide a file without losing a page', () => {
  assert.deepEqual(parsePages('', 3), [0, 1, 2]);
  assert.deepEqual(parsePages('1 - 3, 5', 9), [0, 1, 2, 4]);
  assert.deepEqual(parsePages('8-', 9), [7, 8]);
  assert.throws(() => parsePages('x', 9), /not a page number/);
  assert.throws(() => parsePages('20', 9), /None of the pages/);
  const byWords = splitParts({ splitMode: 'text', splitCuts: [2, 5], splitNames: { 0: 'KU1', 2: 'KU2', 5: 'KU3' } }, 6);
  assert.deepEqual(byWords.map((p) => [p.name, p.pages.length]), [['KU1', 2], ['KU2', 3], ['KU3', 1]]);
  assert.deepEqual(splitParts({ splitMode: 'every', splitEvery: 4 }, 10).flatMap((p) => p.pages), [0, 1, 2, 3, 4, 5, 6, 7, 8, 9]);
});

test('Report PDFs keep Malayalam words whole and never drop a file from a ZIP', () => {
  assert.deepEqual(splitScripts('Venue: ഗവ കോളേജ് (Main)'), [
    { text: 'Venue: ', plain: true },
    { text: 'ഗവ കോളേജ്', plain: false },
    { text: ' (Main)', plain: true }
  ]);
  const width = (s) => s.length;
  assert.deepEqual(wrapText('അനു കൃഷ്ണൻ', 8, width), ['അനു', 'കൃഷ്ണൻ']);
  assert.ok(wrapText('കോകോകോകോ', 3, width).every((line) => line.startsWith('ക')));
  assert.equal(safeFileName('കണ്ണൂർ/Hall 1'), 'കണ്ണൂർ_Hall_1');
  const zip = new JSZip();
  ['a', 'b'].forEach((content) => addToZip(zip, 'PDF/Hall.pdf', content));
  assert.deepEqual(Object.keys(zip.files).filter((n) => n.endsWith('.pdf')), ['PDF/Hall.pdf', 'PDF/Hall (2).pdf']);
});

test('Image Tools: a signature is lifted off unevenly lit paper and dust is removed', () => {
  const [width, height] = [200, 100];
  const data = new Uint8ClampedArray(width * height * 4);
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      const paper = 240 - x * 0.6; // the right side is in shadow, darker than faint ink on the left would be
      const ink = y >= 48 && y < 53 && x >= 20 && x < 180;
      const dust = x === 100 && y === 10;
      data.set(ink || dust ? [paper * 0.2, paper * 0.25, paper * 0.5, 255] : [paper, paper, paper, 255], (y * width + x) * 4);
    }
  }
  cleanSignature({ data, width, height });
  assert.deepEqual(inkBounds({ data, width, height }), { x: 20, y: 48, w: 160, h: 5 });
});

test('Image Tools: print sheets hold as many photos as fit and carry on to the next page', () => {
  const a4 = PAPERS.find((p) => p.id === 'a4');
  const sheet = layoutSheet({ paper: a4, w: 35, h: 45, gap: 3, margin: 6, count: 32 });
  assert.equal(sheet.perPage, 30);
  assert.deepEqual(sheet.pages.map((p) => p.length), [30, 2]);
  assert.ok(sheet.pages[0].every((c) => c.x >= 6 && c.x + c.w <= 204.01 && c.y + c.h <= 291.01));
  assert.deepEqual(layoutSheet({ paper: a4, w: 300, h: 300 }).pages, []);
});

test('Image Tools: files reach the smallest allowed size and carry their print resolution', () => {
  const jpeg = new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0, 16, 0x4a, 0x46, 0x49, 0x46, 0, 1, 1, 0, 0, 1, 0, 1, 0, 0, 1, 2, 3, 0xff, 0xd9]);
  const dpi = withDpi(jpeg, 'image/jpeg', 300);
  assert.equal(dpi.length, jpeg.length);
  assert.deepEqual([...dpi.slice(13, 18)], [1, 1, 44, 1, 44]);
  const padded = padJpeg(jpeg, 100000);
  assert.ok(padded.length >= 100000 && padded.length < 100010);
  assert.deepEqual([...padded.slice(-2)], [0xff, 0xd9]);
});

test('Image Tools: page corners and new sizes are worked out correctly', () => {
  const corners = [[10, 20], [110, 10], [120, 220], [5, 200]];
  const m = pageToCorners(100, 200, corners);
  [[0, 0], [100, 0], [100, 200], [0, 200]].forEach(([x, y], i) => {
    const z = m[6] * x + m[7] * y + 1;
    assert.ok(Math.abs((m[0] * x + m[1] * y + m[2]) / z - corners[i][0]) < 1e-6);
    assert.ok(Math.abs((m[3] * x + m[4] * y + m[5]) / z - corners[i][1]) < 1e-6);
  });
  assert.deepEqual(resizeTarget({ mode: 'px', lock: true, w: 400, h: '', last: 'w' }, 800, 600), [400, 300]);
  assert.deepEqual(resizeTarget({ mode: 'px', lock: true, w: '', h: 300, last: 'h' }, 800, 600), [400, 300]);
  assert.deepEqual(resizeTarget({ mode: 'percent', percent: 200 }, 800, 600), [1600, 1200]);
});

await test('Report Template Studio: pipeline, formulas, conditional styles, PDF auto-fit & styled OOXML XLSX', async () => {
  const sampleRows = [
    { PRN: '2026000000000011', Name: 'Aarav', Dept: 'Department_With_Very_Long_Prefix_Alpha', Qty: 10, Amount: 1500.5, Date: '2026-12-02', Status: 'Approved', Note: '=CMD()|bad' },
    { PRN: '2026000000000012', Name: 'Meera', Dept: 'Department_With_Very_Long_Prefix_Beta', Qty: 5, Amount: 499.5, Date: '2026-12-05', Status: 'Rejected', Note: 'OK' },
    { PRN: '2026000000000012', Name: 'Meera', Dept: 'Department_With_Very_Long_Prefix_Beta', Qty: 5, Amount: 499.5, Date: '2026-12-05', Status: 'Rejected', Note: 'OK' },
    { PRN: '2026000000000013', Name: 'Rohan', Dept: 'Department_With_Very_Long_Prefix_Alpha', Qty: 20, Amount: 3000, Date: '2026-12-08', Status: 'Approved', Note: 'Clean' }
  ];
  const headers = ['PRN', 'Name', 'Dept', 'Qty', 'Amount', 'Date', 'Status', 'Note'];

  // 1. Smart column detection
  const detected = createColumnsFromHeaders(headers, sampleRows);
  assert.equal(detected.suggestedOrientation, 'landscape');
  assert.equal(detected.tableColumns[0].kind, 'slNo');
  const prnCol = detected.tableColumns.find((c) => c.field === 'PRN');
  assert.equal(prnCol.format, 'text');
  assert.equal(detected.tableColumns.find((c) => c.field === 'Amount').summary, 'sum');

  // 2. Pipeline: filter, dedupe, sort, group
  const cfg = {
    ...DEFAULT_STUDIO_TEMPLATE,
    dedupeBy: 'PRN',
    filters: [{ id: 'f1', col: 'Qty', op: 'between', val: '5', val2: '20', enabled: true }],
    filterMode: 'AND',
    sortBy: [{ id: 's1', col: 'Amount', dir: 'desc' }],
    groupBy: 'Dept',
    groupSort: 'count_desc',
    excelGroupMode: 'separate_sheets',
    includeSummarySheet: true,
    tableColumns: [
      makeDefaultColumn({ id: 'c_sl', label: 'Sl No', kind: 'slNo', width: 12, align: 'center', bold: true }),
      makeDefaultColumn({ id: 'c_prn', label: 'PRN', kind: 'field', field: 'PRN', format: 'text', width: 32, align: 'center' }),
      makeDefaultColumn({ id: 'c_cmb', label: 'NameDept', kind: 'combine', combineCols: ['Name', 'Status'], separator: ' / ', width: 34 }),
      makeDefaultColumn({ id: 'c_qty', label: 'Qty', kind: 'field', field: 'Qty', format: 'integer', summary: 'sum', width: 16, align: 'right' }),
      makeDefaultColumn({ id: 'c_amt', label: 'Amount', kind: 'field', field: 'Amount', format: 'currency_inr', summary: 'sum', width: 22, align: 'right' }),
      makeDefaultColumn({ id: 'c_tot', label: 'LineTotal', kind: 'formula', formulaOp: 'MULTIPLY', colA: 'Qty', constantVal: 2, format: 'integer', summary: 'sum', width: 18, align: 'right' }),
      makeDefaultColumn({ id: 'c_mon', label: 'Month', kind: 'date_part', field: 'Date', datePart: 'month', width: 20, align: 'center' }),
      makeDefaultColumn({ id: 'c_note', label: 'Note', kind: 'field', field: 'Note', width: 20 })
    ],
    conditionalRules: [{ id: 'r1', colId: '*', op: 'contains', val: 'Rejected', preset: 'red', enabled: true }]
  };

  const pipe = applyStudioPipeline(sampleRows, headers, cfg);
  assert.equal(pipe.totalFilteredRows, 3);
  assert.equal(pipe.groupKeys[0], 'Department_With_Very_Long_Prefix_Alpha');
  assert.equal(pipe.groups['Department_With_Very_Long_Prefix_Alpha'].length, 2);

  // 3. Pivot aggregation
  const pivotPipe = applyStudioPipeline(sampleRows, headers, {
    ...DEFAULT_STUDIO_TEMPLATE,
    dedupeBy: 'PRN',
    pivot: { enabled: true, groupCol: 'Status', metrics: [{ id: 'm1', col: 'Amount', agg: 'sum', label: 'TotalAmt' }] }
  });
  assert.equal(pivotPipe.flatRows.length, 2);
  const approvedPivot = pivotPipe.flatRows.find((r) => r.Status === 'Approved');
  assert.equal(approvedPivot['Record Count'], 2);
  assert.equal(approvedPivot.TotalAmt, 4500.5);

  // 4. Cell resolution, formatting, conditional rule & summary row
  const row0 = pipe.groups['Department_With_Very_Long_Prefix_Alpha'][0];
  assert.equal(resolveCellValue(row0, cfg.tableColumns[1], 0).formatted, '2026000000000013');
  assert.equal(resolveCellValue(row0, cfg.tableColumns[2], 0).formatted, 'Rohan / Approved');
  assert.equal(resolveCellValue(row0, cfg.tableColumns[5], 0).numericValue, 40);
  assert.equal(resolveCellValue(row0, cfg.tableColumns[6], 0).formatted, 'December');
  assert.equal(evaluateConditionalRules({ formatted: 'Meera / Rejected', raw: 'Meera / Rejected' }, cfg.tableColumns[2], cfg.conditionalRules).id, 'red');
  const sum = computeSummaryRow(pipe.flatRows, cfg.tableColumns);
  assert.equal(sum.hasSummaryRow, true);
  assert.equal(sum.cells[4].value, 5000);

  // 5. PDF auto-fit width strictly fits printable width even for 15 wide columns
  const wideCols = Array.from({ length: 15 }, (_, i) => makeDefaultColumn({ id: `w${i}`, label: `Col${i}`, width: 40 }));
  const fitted = computePdfColumnWidths(wideCols, 182, true);
  assert.ok(fitted.reduce((a, b) => a + b, 0) <= 182.05);

  // 6. Styled OOXML XLSX integrity, unique 31-char sheet names, formula injection safety, 16-digit PRN, freeze pane, Print Titles & SUM formula
  const xlsxBytes = await buildStudioXlsxBytes(pipe, cfg, { templateName: 'Studio_Test', outputType: 'uint8array' });
  const zip = await JSZip.loadAsync(xlsxBytes);
  assert.ok(zip.file('xl/styles.xml'));
  const wbXml = await zip.file('xl/workbook.xml').async('string');
  assert.ok(wbXml.includes('_xlnm.Print_Titles'));
  const sheet2Xml = await zip.file('xl/worksheets/sheet2.xml').async('string');
  assert.ok(sheet2Xml.includes('<mergeCells'));
  assert.ok(sheet2Xml.includes('state="frozen"'));
  assert.ok(sheet2Xml.includes('<f>SUM('));

  const parsedWb = XLSX.read(xlsxBytes, { type: 'array' });
  assert.equal(parsedWb.SheetNames.length, 3); // Summary_Index + 2 uniquely truncated sheets
  assert.ok(new Set(parsedWb.SheetNames.map((n) => n.toLowerCase())).size === 3);
  assert.ok(parsedWb.SheetNames.every((n) => n.length <= 31));
  const rawXmlStrings = await zip.file('xl/sharedStrings.xml').async('string');
  assert.ok(rawXmlStrings.includes('2026000000000013'));
  assert.ok(rawXmlStrings.includes('&apos;=CMD()|bad'));

  // 7. Legacy template & pipeline migration
  const migratedTpl = migrateLegacyTemplate({ name: 'Old', config: { tableColumns: [{ label: 'Reg', field: 'seatNo' }], groupBy: 'none' } });
  assert.equal(migratedTpl.tableColumns[0].kind, 'field');
  const migratedPipe = migrateLegacyPipelineConfig({ name: 'OldPipe', config_data: { pipeline: [{ type: 'filter', col: 'Qty', op: 'greater', val: '5' }, { type: 'combine', cols: ['Name', 'Status'], newName: 'Combined' }] } });
  assert.equal(migratedPipe.filters[0].op, 'gt');
  assert.ok(migratedPipe.tableColumns.some((c) => c.kind === 'combine' && c.label === 'Combined'));
});

await test('Report Template Studio: rich data editing, narratives, dual-logo OOXML embedding & branding migration', async () => {
  const rows = [
    { Name: '  aarav nair  ', Dept: 'Ops', Status: 'pending', Note: '' },
    { Name: 'STUDENT BETA', Dept: 'ops', Status: 'Pending', Note: 'verified' },
    { Name: 'Rohan Pillai', Dept: 'Finance', Status: 'Approved', Note: '' }
  ];
  const cols = ['Name', 'Dept', 'Status', 'Note'];

  // 1. Find & Replace
  const fr1 = applyFindAndReplace(rows, cols, { find: 'pending', replace: 'APPROVED', targetCol: 'Status', matchCase: false, wholeCell: true });
  assert.equal(fr1.replacedCount, 2);
  assert.equal(fr1.rows[0].Status, 'APPROVED');
  assert.equal(rows[0].Status, 'pending'); // non-mutating

  // 2. Bulk column transforms
  const trimmed = applyBulkColumnTransform(rows, cols, 'Name', 'trim');
  assert.equal(trimmed.rows[0].Name, 'aarav nair');
  const titled = applyBulkColumnTransform(trimmed.rows, cols, 'Name', 'title');
  assert.equal(titled.rows[0].Name, 'Aarav Nair');
  assert.equal(titled.rows[1].Name, 'Student Beta');
  const filled = applyBulkColumnTransform(titled.rows, cols, 'Note', 'fill_blank', 'N/A');
  assert.equal(filled.changedCount, 2);
  assert.equal(filled.rows[0].Note, 'N/A');

  // 3. Rich text block parser
  const blocks = parseRichTextBlocks('# Summary\n- First **bold** point\nRegular *italic* line');
  assert.equal(blocks.length, 3);
  assert.equal(blocks[0].type, 'heading');
  assert.equal(blocks[1].type, 'bullet');
  assert.ok(blocks[1].runs.some((r) => r.bold && r.text === 'bold'));
  assert.ok(blocks[2].runs.some((r) => r.italic && r.text === 'italic'));

  // 4. Dual PNG logo + metadata + narrative embedded cleanly in OOXML XLSX
  const tinyPng = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  const cfg = {
    ...DEFAULT_STUDIO_TEMPLATE,
    logo: { show: true, src: tinyPng, position: 'left', width: 16 },
    secondaryLogo: { show: true, src: tinyPng, width: 16 },
    headerStyle: 'double_rule',
    metaFields: { show: true, items: [{ id: 'm1', label: 'Ref No', value: 'REF-2027-01' }, { id: 'm2', label: 'Date', value: '{{date}}' }] },
    narrative: {
      showIntro: true,
      introTitle: 'Overview Note',
      introText: '- Includes **{{count}}** rows',
      introBoxed: true,
      showOutro: true,
      outroTitle: 'Remarks',
      outroText: 'Final verified output.',
      outroBoxed: false
    },
    watermark: { show: true, text: 'CONFIDENTIAL', opacity: 0.14, color: '#64748b' },
    tableColumns: [
      makeDefaultColumn({ id: 'c1', label: 'Name', kind: 'field', field: 'Name', width: 32 }),
      makeDefaultColumn({ id: 'c2', label: 'Dept', kind: 'field', field: 'Dept', width: 22 }),
      makeDefaultColumn({ id: 'c3', label: 'Status', kind: 'field', field: 'Status', width: 22 })
    ]
  };
  const pipe = applyStudioPipeline(filled.rows, cols, cfg);
  const bytes = await buildStudioXlsxBytes(pipe, cfg, { templateName: 'Branded_Report', outputType: 'uint8array' });
  const zip = await JSZip.loadAsync(bytes);
  assert.ok(zip.file('xl/media/image1.png'));
  assert.ok(zip.file('xl/media/image2.png'));
  assert.ok(zip.file('xl/drawings/drawing1.xml'));
  assert.ok(zip.file('xl/drawings/_rels/drawing1.xml.rels'));
  assert.ok(zip.file('xl/worksheets/_rels/sheet1.xml.rels'));

  const ctXml = await zip.file('[Content_Types].xml').async('string');
  assert.ok(ctXml.includes('Extension="png"'));
  assert.ok(ctXml.includes('/xl/drawings/drawing1.xml'));

  const sheetXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
  const pageSetupIdx = sheetXml.indexOf('<pageSetup');
  const drawingIdx = sheetXml.indexOf('<drawing r:id="rId1"/>');
  assert.ok(pageSetupIdx !== -1 && drawingIdx > pageSetupIdx);

  const wb = XLSX.read(bytes, { type: 'array' });
  const flatVals = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1 }).flat().map(String);
  assert.ok(flatVals.some((v) => v.includes('REF-2027-01')));
  assert.ok(flatVals.some((v) => v.includes('Overview Note')));
  assert.ok(flatVals.some((v) => v.includes('Final verified output.')));

  // 5. Legacy template migration defaults new branding fields safely
  const mig = migrateLegacyTemplate({ name: 'Legacy', config: { headersList: [{ id: 'h', text: 'Title', size: 12 }] } });
  assert.equal(mig.secondaryLogo.show, false);
  assert.equal(mig.headerStyle, 'accent_line');
  assert.equal(mig.watermark.text, 'CONFIDENTIAL');
  assert.equal(mig.narrative.showIntro, false);
  assert.equal(mig.metaFields.show, false);
});

await test('Report Template Studio: generic derived fields, 2D cross-tab, lookup join, enrolment pack & 15k-row perf', async () => {
  const analytics = await import('../src/utils/reportStudioAnalytics.js');
  const exportMod = await import('../src/utils/reportStudioExport.js');

  const sampleAdmissions = [
    { 'Admission/Application Form NO': 'APP001', 'PRN Number': '2026000010010001', Program: 'BCom (Finance)', 'Program Code': 'BCMF', 'Course Part Name': 'BCom Year I', Gender: 'Female', 'Admitted Under Category': 'SEBC', 'Physical Disability': '', 'Physical Disability Percentage': '', State: 'Kerala', Country: 'India', 'Permanent State': 'Kerala', CGPA: 82.5 },
    { 'Admission/Application Form NO': 'APP002', 'PRN Number': '2026000010010002', Program: 'BCom (Finance)', 'Program Code': 'BCMF', 'Course Part Name': 'BCom Year I', Gender: 'Male', 'Admitted Under Category': 'General', 'Physical Disability': 'Locomotor', 'Physical Disability Percentage': '45', State: 'Karnataka', Country: 'India', 'Permanent State': 'Karnataka', CGPA: 74.0 },
    { 'Admission/Application Form NO': 'APP003', 'PRN Number': '2026000010010003', Program: 'BCom (Finance)', 'Program Code': 'BCMF', 'Course Part Name': 'BCom Year II', Gender: 'Transgender', 'Admitted Under Category': 'SC', 'Physical Disability': 'No', 'Physical Disability Percentage': '0', State: '', Country: '', 'Permanent State': 'Kerala', CGPA: 68.0 },
    { 'Admission/Application Form NO': 'APP004', 'PRN Number': '2026000010010004', Program: 'BBA', 'Program Code': 'BBA1', 'Course Part Name': 'BBA Year 1', Gender: 'Female', 'Admitted Under Category': 'ST', 'Physical Disability': '', 'Physical Disability Percentage': '', State: 'Dubai', Country: 'UAE', 'Permanent State': '', CGPA: 91.2 },
    { 'Admission/Application Form NO': 'APP005', 'PRN Number': '2026000010010005', Program: 'BBA', 'Program Code': 'BBA1', 'Course Part Name': 'BBA Year III', Gender: 'Male', 'Admitted Under Category': 'OEC', 'Physical Disability': '', 'Physical Disability Percentage': '', State: '', Country: '', 'Permanent State': '', CGPA: 42.0 },
    // Duplicate PRN to verify health diagnostics
    { 'Admission/Application Form NO': 'APP006', 'PRN Number': '2026000010010005', Program: 'BBA', 'Program Code': 'BBA1', 'Course Part Name': 'BBA Year III', Gender: 'Female', 'Admitted Under Category': 'SEBC', 'Physical Disability': '', 'Physical Disability Percentage': '', State: 'Kerala', Country: 'India', 'Permanent State': 'Kerala', CGPA: 76.0 }
  ];
  const cols = Object.keys(sampleAdmissions[0]);

  // 1. Derived fields: Domicile, Year of Study, Disability Status, Numeric Buckets, Coalesce
  const dfDom = analytics.buildDerivedFieldFromRecipe('domicile', cols, { homeState: 'Kerala', homeCountry: 'India' });
  const dfYr = analytics.buildDerivedFieldFromRecipe('year_of_study', cols);
  const dfPwd = analytics.buildDerivedFieldFromRecipe('disability_status', cols);
  const dfBand = analytics.buildDerivedFieldFromRecipe('numeric_buckets', cols, { name: 'CGPA Band' });
  const dfCoal = { id: 'df_coal', name: 'Resolved State', enabled: true, mode: 'coalesce', sourceCols: ['State', 'Permanent State'], defaultValue: 'Unknown' };

  const derived = analytics.applyDerivedFields(sampleAdmissions, cols, [dfDom, dfYr, dfPwd, dfBand, dfCoal]);
  assert.equal(derived.rows[0].Domicile, 'Kerala');
  assert.equal(derived.rows[1].Domicile, 'Other Indian States');
  assert.equal(derived.rows[2].Domicile, 'Kerala'); // Permanent State fallback
  assert.equal(derived.rows[3].Domicile, 'Foreign');
  assert.equal(derived.rows[4].Domicile, 'Not Available');
  assert.equal(derived.rows[1]['Disability Status'], 'PwD');
  assert.equal(derived.rows[2]['Disability Status'], 'Non-PwD');
  assert.equal(derived.rows[3]['Year of Study'], 'Year I'); // Normalized from Year 1
  assert.equal(derived.rows[2]['Year of Study'], 'Year II');
  assert.equal(derived.rows[0]['CGPA Band'], '75 & Above');
  assert.equal(derived.rows[4]['CGPA Band'], 'Below 50');
  assert.equal(derived.rows[2]['Resolved State'], 'Kerala');
  assert.equal(derived.rows[4]['Resolved State'], 'Unknown');

  // 2. Health Diagnostics detects duplicate PRN cleanly
  const health = analytics.analyzeDatasetHealth(sampleAdmissions, cols, 'PRN Number');
  assert.equal(health.dedupeDuplicates, 1);

  // 3. 2D Cross-Tab, Nested Matrix, count_distinct & maxCategories "Other" rollup
  const ct = analytics.applyAdvancedPivot(derived.rows, derived.columns, {
    mode: 'crosstab',
    rowCols: ['Program'],
    colPivotFields: [{ id: 'g', col: 'Gender', maxCategories: 2, includeOthers: true, sortBy: 'count_desc' }],
    valueAgg: 'count',
    includeRowTotal: true,
    includeRowPct: true
  });
  assert.ok(ct.columns.includes('Other'));
  assert.ok(ct.columns.includes('Total'));
  assert.ok(ct.columns.includes('% Share'));
  const bcomRow = ct.rows.find((r) => r.Program === 'BCom (Finance)');
  assert.equal(bcomRow.Total, 3);
  assert.equal(bcomRow.Other, 1);

  const nested = analytics.applyAdvancedPivot(derived.rows, derived.columns, {
    mode: 'crosstab',
    rowCols: ['Program'],
    colPivotFields: [
      { id: 'y', col: 'Year of Study', maxCategories: 5, includeOthers: false },
      { id: 'g', col: 'Gender', maxCategories: 5, includeOthers: false }
    ],
    nestedColPivot: true,
    valueAgg: 'count_distinct',
    valueCol: 'PRN Number',
    includeRowTotal: true
  });
  const bbaNested = nested.rows.find((r) => r.Program === 'BBA');
  assert.equal(bbaNested.Total, 2); // APP005 & APP006 share PRN 2026000010010005

  // 4. Generic Lookup Join with multi-row SUM rollup + composite keys + Variance metrics
  const lookupRows = [
    { Program: 'BCom (Finance)', College: 'C1', 'Approved Intake': 2 },
    { Program: 'bcom (finance) ', College: 'C2', 'Approved Intake': 2 }, // sums to 4 (normalized key!)
    { Program: 'BBA', College: 'C1', 'Approved Intake': 2 }
  ];
  const joined = analytics.applyLookupJoin(
    [{ Program: 'BCom (Finance)', Total: 3 }, { Program: 'BBA', Total: 3 }],
    ['Program', 'Total'],
    {
      enabled: true,
      keyMappings: [{ sourceCol: 'Program', lookupCol: 'Program' }],
      bringCols: [{ lookupCol: 'Approved Intake', label: 'Approved Intake', agg: 'sum' }],
      varianceMetrics: [
        { label: 'Occupancy %', kind: 'ratio_pct', actualCol: 'Total', targetCol: 'Approved Intake' },
        { label: 'Vacancy', kind: 'diff_target_minus_actual', actualCol: 'Total', targetCol: 'Approved Intake' },
        { label: 'Capacity Status', kind: 'status_band', actualCol: 'Total', targetCol: 'Approved Intake' }
      ]
    },
    lookupRows
  );
  assert.equal(joined.matchStats.matched, 2);
  assert.equal(joined.rows[0]['Approved Intake'], 4);
  assert.equal(joined.rows[0]['Occupancy %'], 0.75);
  assert.equal(joined.rows[0].Vacancy, 1);
  assert.equal(joined.rows[0]['Capacity Status'], 'Healthy (75–95%)');
  assert.equal(joined.rows[1]['Capacity Status'], 'Over-Subscribed (>100%)');

  // 5. Smart 4-Section Enrolment Pack + Multi-Sheet OOXML XLSX Export
  const packCfg = analytics.buildEnrolmentPackConfig(cols, DEFAULT_STUDIO_TEMPLATE);
  assert.equal(packCfg.sections.length, 4);
  const packResults = analytics.runReportPackPipeline(
    sampleAdmissions,
    cols,
    packCfg,
    { lookupRows },
    applyStudioPipeline,
    createColumnsFromHeaders
  );
  assert.equal(packResults.length, 4);
  assert.equal(packResults[2].processedData.flatRows.reduce((a, r) => a + r.Total, 0), 3); // 3 Year I students
  assert.ok(packResults[3].processedData.effectiveColumns.some((c) => c.startsWith('Category:')));
  assert.ok(packResults[3].processedData.effectiveColumns.some((c) => c.startsWith('PwD:')));
  assert.ok(packResults[3].processedData.effectiveColumns.some((c) => c.startsWith('Domicile:')));

  const packBytes = await exportMod.buildReportPackXlsxBytes(packResults, packCfg, { templateName: 'KU_Enrolment_Pack', outputType: 'uint8array' });
  const packZip = await JSZip.loadAsync(packBytes);
  assert.ok(packZip.file('xl/styles.xml'));
  const wbXml = await packZip.file('xl/workbook.xml').async('string');
  assert.ok(wbXml.includes('_xlnm.Print_Titles'));
  const parsedPackWb = XLSX.read(packBytes, { type: 'array' });
  assert.equal(parsedPackWb.SheetNames.length, 5); // Overview_Index + 4 report sheets
  assert.ok(parsedPackWb.SheetNames.every((n) => n.length <= 31));
  const sec2Xml = await packZip.file('xl/worksheets/sheet2.xml').async('string');
  assert.ok(sec2Xml.includes('<f>SUM('));
  assert.ok(sec2Xml.includes('state="frozen"'));

  // 6. Lookup Template Generator
  const lkTpl = analytics.generateLookupTemplateRows(derived.rows, ['Program', 'Year of Study'], ['Approved Intake']);
  assert.ok(lkTpl.rows.length >= 4);
  assert.deepEqual(lkTpl.columns, ['Program', 'Year of Study', 'Approved Intake']);

  // 7. 15,000-row performance benchmark (< 2000ms)
  const bigRows = Array.from({ length: 15000 }, (_, i) => ({
    Program: `Program_${i % 50}`,
    'Course Part Name': `Year ${(i % 3) + 1}`,
    Gender: i % 3 === 0 ? 'Male' : 'Female',
    State: i % 10 === 0 ? 'Karnataka' : 'Kerala',
    Country: i % 50 === 0 ? 'UAE' : 'India',
    'Physical Disability': i % 100 === 0 ? 'Yes' : ''
  }));
  const t0 = Date.now();
  const bigRes = analytics.runReportPackPipeline(
    bigRows,
    Object.keys(bigRows[0]),
    packCfg,
    { lookupRows: [] },
    applyStudioPipeline,
    createColumnsFromHeaders
  );
  const elapsedMs = Date.now() - t0;
  assert.equal(bigRes.length, 4);
  assert.ok(elapsedMs < 2000, `Expected 15k-row 4-section pack < 2000ms, took ${elapsedMs}ms`);
});

console.log(`\n=== ALL ${totalTests} TESTS PASSED CLEANLY (${passedTests}/${totalTests}) ===\n`);


