import * as XLSX from 'xlsx';
import {
  UPS_FAILED_SHEET_HEADERS,
  ATOM_TRANSACTION_FALLBACK_HEADERS,
  EPAY_TRANSACTION_FALLBACK_HEADERS,
  forceTextColumns
} from './paymentReconciliationHelpers.js';
import { CONFIDENTIAL_SECTION_COLUMNS } from './confisectionHelpers.js';
import { USER_DETAILS_HEADERS } from '../data/userDetailsData.js';

/**
 * Normalizes a column spec (either a string header or rich column object).
 */
const normalizeColSpec = (col) => {
  if (typeof col === 'string') {
    return { header: col, required: 'Optional', format: 'Text', description: col, width: Math.max(col.length + 4, 16), asText: false };
  }
  const header = String(col?.header || '').trim();
  return {
    header,
    required: col?.required || 'Optional',
    format: col?.format || (col?.asText ? 'Text (@)' : 'Text'),
    description: col?.description || header,
    width: col?.width || Math.max(header.length + 4, 18),
    asText: Boolean(col?.asText)
  };
};

/**
 * Builds an Excel workbook containing:
 *  - Each specified data sheet with exact headers + at least 3 sample rows
 *  - A final "Instructions_Guide" sheet explaining every column, required status, format, and sample value
 */
export function buildGuidedExcelWorkbook({ title = 'Excel Import Template', overview = '', sheets = [] } = {}) {
  const wb = XLSX.utils.book_new();
  const guideRows = [
    [title],
    [overview || 'Fill your data in the first sheet(s) keeping the exact column headers intact. Do not rename column headers.'],
    [],
    ['Sheet Name', 'Column Header', 'Required?', 'Accepted Format', 'What to Fill (Explanation)', 'Sample Value']
  ];

  for (const sheetSpec of sheets) {
    const sheetName = String(sheetSpec.name || 'Template_Data').slice(0, 31);
    const colSpecs = (sheetSpec.columns || []).map(normalizeColSpec);
    const headers = colSpecs.map(c => c.header);
    const rawRows = Array.isArray(sheetSpec.rows) ? sheetSpec.rows : [];

    // Ensure non-empty rows stay aligned to headers
    const aoaRows = [
      headers,
      ...rawRows.map(row => {
        if (Array.isArray(row)) {
          return headers.map((_, idx) => (row[idx] !== undefined && row[idx] !== null ? row[idx] : ''));
        }
        return headers.map(h => (row && row[h] !== undefined && row[h] !== null ? row[h] : ''));
      })
    ];

    const ws = XLSX.utils.aoa_to_sheet(aoaRows);
    ws['!cols'] = colSpecs.map(c => ({ wch: c.width }));
    const textCols = colSpecs.filter(c => c.asText).map(c => c.header);
    if (textCols.length > 0) {
      forceTextColumns(ws, textCols);
    }
    XLSX.utils.book_append_sheet(wb, ws, sheetName);

    // Populate Instructions_Guide entries for every column of this sheet
    const firstRow = aoaRows[1] || [];
    colSpecs.forEach((col, cIdx) => {
      const sampleVal = firstRow[cIdx] !== undefined && firstRow[cIdx] !== '' ? String(firstRow[cIdx]) : '—';
      guideRows.push([
        sheetName,
        col.header,
        col.required,
        col.format,
        col.description,
        sampleVal
      ]);
    });
  }

  const wsGuide = XLSX.utils.aoa_to_sheet(guideRows);
  wsGuide['!cols'] = [
    { wch: 24 },
    { wch: 34 },
    { wch: 14 },
    { wch: 22 },
    { wch: 62 },
    { wch: 36 }
  ];
  XLSX.utils.book_append_sheet(wb, wsGuide, 'Instructions_Guide');
  return wb;
}

/**
 * Generates and downloads a guided Excel template workbook directly in the browser.
 */
export function downloadGuidedExcelTemplate(spec) {
  const wb = buildGuidedExcelWorkbook(spec);
  XLSX.writeFile(wb, spec.filename || 'Import_Template.xlsx');
  return wb;
}

/**
 * Centralized definitions for all guided Excel import templates across Report Studio.
 * Every data sheet includes field explanations + at least 3 realistic synthetic sample rows.
 */
export const EXCEL_IMPORT_TEMPLATES = {
  admissionImport: {
    filename: 'Admission_Allotment_Import_Template.xlsx',
    title: 'Admission Import & Transformation Engine — Source Template',
    overview: 'Upload your Kannur University candidate allotment Excel file. Sheet 1 shows all recognized fields with 3 sample students.',
    sheets: [
      {
        name: 'Candidate_Allotment',
        columns: [
          { header: 'Name', required: 'Yes', format: 'Text', description: 'Full name of the admitted student as per certificate.', width: 22 },
          { header: 'Gender', required: 'Yes', format: 'Male / Female / Transgender', description: 'Candidate gender.', width: 12 },
          { header: 'DOB', required: 'Yes', format: 'DD/MM/YYYY (Text)', description: 'Date of Birth in DD/MM/YYYY; converted automatically to YY-MM-DD.', width: 14, asText: true },
          { header: 'Mobile', required: 'Yes', format: '10-digit Number', description: 'Candidate 10-digit mobile number.', width: 14, asText: true },
          { header: 'Email', required: 'Yes', format: 'Email', description: 'Candidate email address.', width: 26 },
          { header: 'AadhaarNumber', required: 'Optional', format: '12-digit Text', description: 'Candidate 12-digit Aadhaar ID (stored as text to avoid scientific notation).', width: 16, asText: true },
          { header: 'ABCId', required: 'Optional', format: '12-digit Text', description: 'Academic Bank of Credits (ABC / APAAR) 12-digit ID.', width: 16, asText: true },
          { header: 'PGM Name', required: 'Yes', format: 'Exact Programme Reference', description: 'Kannur Admission Portal Programme Name (matched via Programme Master Directory).', width: 38 },
          { header: 'ProgramCode', required: 'Auto / Optional', format: 'Text Code', description: 'University ProgramCode; auto-filled from Programme Master if left blank.', width: 15 },
          { header: 'workFlowId', required: 'Auto / Optional', format: 'Numeric ID', description: 'Target portal workflow ID; auto-filled from Programme Master.', width: 12 },
          { header: 'CollegeCode', required: 'Auto / Optional', format: 'Numeric/Text Code', description: 'College Code; used to resolve CollegeId and College Name.', width: 14 },
          { header: 'College Name', required: 'Yes', format: 'Text', description: 'Admitted College or University Department name.', width: 36 },
          { header: 'Category', required: 'Yes', format: 'Text', description: 'Social/Reservation Category (General, SC, ST, OBC, SEBC-Muslim, etc.).', width: 22 },
          { header: 'Caste', required: 'Optional', format: 'Text', description: 'Candidate caste/community (resolved to CasteId).', width: 18 },
          { header: 'Religion', required: 'Yes', format: 'Hindu / Islam / Christian / Others', description: 'Candidate religion (resolved to religionId).', width: 16 },
          { header: 'CountryName', required: 'Optional', format: 'Text', description: 'Nationality / Country (defaults to India -> 107).', width: 14 },
          { header: 'corrStateName', required: 'Yes', format: 'Text', description: 'State of correspondence (defaults/maps via State Master, e.g. Kerala -> 18).', width: 16 },
          { header: 'corrAddress', required: 'Yes', format: 'Text', description: 'House name / street communication address.', width: 30 },
          { header: 'corrCity', required: 'Yes', format: 'Text', description: 'City / Town / District.', width: 16 },
          { header: 'corrPin', required: 'Yes', format: '6-digit Pin Code', description: 'Postal PIN code.', width: 10, asText: true },
          { header: 'QualificationName', required: 'Yes', format: 'HSE - Kerala / CBSE / ISC', description: 'Qualifying +2 / Higher Secondary Board.', width: 18 },
          { header: 'Stream', required: 'Yes', format: 'Science / Commerce / Humanities', description: 'Plus Two academic stream.', width: 14 },
          { header: 'CertificateNumber', required: 'Optional', format: 'Text / Register No', description: 'Plus Two register/certificate number.', width: 18, asText: true },
          { header: 'MarksObtained', required: 'Optional', format: 'Number', description: 'Total marks scored in qualifying examination.', width: 14 },
          { header: 'MarksOutOf', required: 'Optional', format: 'Number', description: 'Maximum possible marks in qualifying examination.', width: 12 },
          { header: 'Result Date', required: 'Optional', format: 'DD/MM/YYYY (Text)', description: 'Result declaration date (formatted to YY-MM-DD in output).', width: 14, asText: true }
        ],
        rows: [
          ['ANANYA KRISHNAN', 'Female', '14/05/2008', '9800000001', 'ananya.sample@example.edu', '123456789012', '100020003001', 'FYUGP BA English', 'UCAENGGS25', '77', '330', 'Government Brennen College, Thalassery', 'General', 'Nair', 'Hindu', 'India', 'Kerala', 'Rose Villa, Thalassery', 'Kannur', '670101', 'HSE - Kerala', 'Humanities', 'HSE2026001', 1050, 1200, '20/05/2026'],
          ['MUHAMMED RASHID', 'Male', '06/10/2008', '9800000002', 'rashid.sample@example.edu', '123456789013', '100020003002', 'FYUGP BCom Finance', 'UCCCFNGS25', '100', '358', 'Govt College Kasargod, Kasargod', 'SEBC-Muslim', 'Mappila', 'Islam', 'India', 'Kerala', 'Green Lane, Vidyanagar', 'Kasaragod', '671123', 'CBSE', 'Commerce', 'CBSE2026002', 445, 500, '20/05/2026'],
          ['SREELAKSHMI P', 'Female', '22/08/2007', '9800000003', 'sree.sample@example.edu', '123456789014', '100020003003', 'Five Year Integrated Masters Programme in  Clinical Psychology', 'PFPSYGS25', '151', '432', 'School of Behavioural Sciences, Mangattuparamba', 'Scheduled Castes', 'Pulayan', 'Hindu', 'India', 'Kerala', 'Kunnoth House, Payyannur', 'Kannur', '670307', 'HSE - Kerala', 'Science', 'HSE2026003', 1020, 1200, '20/05/2026']
        ]
      }
    ]
  },

  admissionRowWise: {
    filename: 'Admission_RowWise_Allocation_Template.xlsx',
    title: 'Admission Report Maker (Row Wise) — Wide Course Allocation Template',
    overview: 'Reshapes wide CourseCode1..N and CourseName1..N columns into normalized row-wise allocations.',
    sheets: [
      {
        name: 'Wide_Course_Data',
        columns: [
          { header: 'PRN', required: 'Yes', format: 'Text', description: 'Student Permanent Registration Number (keep as text).', width: 20, asText: true },
          { header: 'Student Name', required: 'Yes', format: 'Text', description: 'Student full name.', width: 22 },
          { header: 'Program', required: 'Yes', format: 'Text', description: 'Programme full name.', width: 42 },
          { header: 'Part', required: 'Yes', format: 'Text', description: 'Programme part/year (e.g. BA Year I).', width: 16 },
          { header: 'Term', required: 'Yes', format: 'Text', description: 'Semester term (e.g. SEMESTER I).', width: 15 },
          { header: 'Institute Code', required: 'Yes', format: 'Text/Number', description: 'College or Department code.', width: 14 },
          { header: 'Institute Name', required: 'Yes', format: 'Text', description: 'College or Department name.', width: 32 },
          { header: 'ParentGroupName', required: 'Optional', format: 'Text', description: 'Parent group name (if blank, copies ImmediateParentGroupName).', width: 20 },
          { header: 'ImmediateParentGroupName', required: 'Optional', format: 'Text', description: 'Immediate subject group.', width: 24 },
          { header: 'CourseCode1', required: 'Yes', format: 'Text Code', description: 'First course code (paired with CourseName1). Add CourseCode4..N as needed.', width: 16 },
          { header: 'CourseName1', required: 'Yes', format: 'Text', description: 'First course title.', width: 30 },
          { header: 'CourseCode2', required: 'Optional', format: 'Text Code', description: 'Second course code.', width: 16 },
          { header: 'CourseName2', required: 'Optional', format: 'Text', description: 'Second course title.', width: 30 },
          { header: 'CourseCode3', required: 'Optional', format: 'Text Code', description: 'Third course code.', width: 16 },
          { header: 'CourseName3', required: 'Optional', format: 'Text', description: 'Third course title.', width: 30 }
        ],
        rows: [
          ['20250126001001', 'ANANYA KRISHNAN', 'Bachelor of Arts in English', 'BA Year I', 'SEMESTER I', '330', 'Government Brennen College', 'DSC English', 'DSC English Core', 'KU1DSCENG101', 'Introduction to Literature', 'KU1AECENG101', 'Communicative English', 'KU1MDCENG101', 'Media Literacy'],
          ['20250126001002', 'MUHAMMED RASHID', 'Bachelor of Commerce', 'BCom Year I', 'SEMESTER I', '358', 'Govt College Kasargod', 'DSC Commerce', 'DSC Commerce Finance', 'KU1DSCCOM101', 'Financial Accounting', 'KU1AECCOM101', 'Business Communication', '', ''],
          ['20250126001003', 'SREELAKSHMI P', 'Five Year Integrated Clinical Psychology', 'FYIMP Year I', 'SEMESTER I', '432', 'School of Behavioural Sciences', 'DSC Psychology', 'DSC Clinical Psychology', 'KU1DSCPSY101', 'Foundations of Psychology', 'KU1AECPSY101', 'Academic Writing', 'KU1VACPSY101', 'Mental Health Basics']
        ]
      }
    ]
  },

  paymentUps: {
    filename: 'UPS_Transactions_Input_Template.xlsx',
    title: 'Fee Payment Reconciliation — UPS Source Template',
    overview: 'Exact UPS export format (17 columns). Preserve CLIENTAPPTRANSCATIONREFERENCENUMBER as Text so 17-digit IDs do not truncate.',
    sheets: [
      {
        name: 'UPS_Transactions',
        columns: UPS_FAILED_SHEET_HEADERS.map(h => ({
          header: h,
          required: ['CLIENTAPPTRANSCATIONREFERENCENUMBER', 'AMOUNT', 'UPSSTATUS'].includes(h) ? 'Yes' : 'Recommended',
          format: h.includes('REFERENCE') || h.startsWith('REF') ? 'Text (@)' : h === 'AMOUNT' ? 'Number (INR)' : 'Text',
          description:
            h === 'CLIENTAPPTRANSCATIONREFERENCENUMBER'
              ? 'Primary 17-digit UPS order reference matched against ATOM/SBI ePay.'
              : h === 'UPSSTATUS'
              ? 'Payment status in UPS (e.g. Failed, Initiated, Success).'
              : h === 'AMOUNT'
              ? 'Transaction amount in INR.'
              : h === 'TRANSACTIONDATE'
              ? 'Transaction timestamp.'
              : `UPS transaction metadata field (${h}).`,
          width: h.length > 22 ? 32 : 18,
          asText: h.includes('REFERENCE') || h.startsWith('REF') || h === 'TRANSACTIONDATE'
        })),
        rows: [
          ['2026-12-16 10:14:33.0', '114', 'Kannur', '267', 'Student Exam form Submission', 1015, '20261216000000005', 'NA', 'Online Exam Form Submission', 'goLang', '2026000000000031', '32852', '36', '204616', '259', '', 'Failed'],
          ['2026-12-16 11:06:42.0', '114', 'Kannur', '267', 'Student Exam form Submission', 675, '20261216000000006', 'NA', 'Online Exam Form Submission', 'goLang', '2025000000000032', '26222', '83', '217728', '243', '', 'Failed'],
          ['2026-12-16 14:20:57.0', '114', 'Kannur', '267', 'Student Exam form Submission', 1015, '20261216000000007', 'NA', 'Online Exam Form Submission', 'goLang', '2026000000000033', '33296', '87', '213784', '261', '', 'Success']
        ]
      }
    ]
  },

  paymentGateway: {
    filename: 'Payment_Gateway_ATOM_and_SBI_ePay_Template.xlsx',
    title: 'Fee Payment Reconciliation — Gateway MIS Template (ATOM & SBI ePay)',
    overview: 'Upload either an ATOM sheet OR an SBI ePay sheet (or separate files). SBI ePay MERCHANT ORDER NO may include _114 suffix and still matches UPS.',
    sheets: [
      {
        name: 'ATOM_Gateway_Sample',
        columns: ATOM_TRANSACTION_FALLBACK_HEADERS.map(h => ({
          header: h,
          required: ['Merchant Txn ID', 'Atom Txn ID', 'Amount', 'Txn Status'].includes(h) ? 'Yes' : 'Optional',
          format: h.includes('ID') || h.includes('No') ? 'Text (@)' : h === 'Amount' ? 'Number' : 'Text',
          description:
            h === 'Merchant Txn ID'
              ? 'Matches UPS CLIENTAPPTRANSCATIONREFERENCENUMBER.'
              : h === 'Txn Status'
              ? 'Gateway payment status (e.g. Ok, Success, Initiated, Failed).'
              : `ATOM MIS column (${h}).`,
          width: 20,
          asText: h.includes('ID') || h.includes('No') || h.includes('Date')
        })),
        rows: [
          ['Kannur Univ', '100001', '114', '11000998877001', '20261216000000005', 'SUCCESS', 1015, 'INR', '16-12-2026 10:15:00', 'EXAM', 'NB', 'SBI', 'Ok', 'RNS', 'BANKREF001', 'AUTH01', '', '', '17-12-2026', 'EDU', 'NB', 'Exam Fee', '', ''],
          ['Kannur Univ', '100001', '114', '11000998877002', '20261216000000006', 'SUCCESS', 675, 'INR', '16-12-2026 11:05:00', 'EXAM', 'UPI', 'HDFC', 'Ok', 'Settled', 'BANKREF002', 'AUTH02', '', '', '17-12-2026', 'EDU', 'UPI', 'Exam Fee', '', ''],
          ['Kannur Univ', '100001', '114', '11000998877003', '20261216000000007', 'SUCCESS', 1015, 'INR', '16-12-2026 14:20:00', 'EXAM', 'CARD', 'ICICI', 'Ok', 'Settled', 'BANKREF003', 'AUTH03', '', '', '17-12-2026', 'EDU', 'CC', 'Exam Fee', '', '']
        ]
      },
      {
        name: 'SBI_ePay_Gateway_Sample',
        columns: EPAY_TRANSACTION_FALLBACK_HEADERS.map(h => ({
          header: h,
          required: ['MERCHANT ORDER NO', 'ATRN', 'MERCHANT ORDER AMOUNT', 'STATUS'].includes(h) ? 'Yes' : 'Optional',
          format: ['ATRN', 'MERCHANT ORDER NO', 'GATEWAY TRACE NUMBER', 'CIN NUMBER'].includes(h) ? 'Text (@)' : h.includes('AMOUNT') ? 'Number' : 'Text',
          description:
            h === 'MERCHANT ORDER NO'
              ? '17-digit reference (optionally ending with _114 CLIENTAPPLICATIONID) matching UPS.'
              : h === 'STATUS'
              ? 'Gateway payment status (e.g. SUCCESS, PENDING, FAIL).'
              : `SBI ePay MIS column (${h}).`,
          width: 24,
          asText: true
        })),
        rows: [
          ['16-12-2026 10:12:00', '16-12-2026 10:14:33', '8970011223344', '20261216000000005_114', 'TRC0001', '1015.00', 'SUCCESS', 'Transaction Completed', 'SBI', 'NB', 'CIN001', 'STUDENT ALPHA', 'alpha@example.edu', '9800000001'],
          ['16-12-2026 11:04:10', '16-12-2026 11:06:42', '8970011223345', '20261216000000006_114', 'TRC0002', '675.00', 'SUCCESS', 'Transaction Completed', 'UPI', 'UPI', 'CIN002', 'STUDENT BETA', 'beta@example.edu', '9800000002'],
          ['16-12-2026 14:18:50', '16-12-2026 14:20:57', '8970011223346', '20261216000000007', 'TRC0003', '1015.00', 'SUCCESS', 'Transaction Completed', 'DC', 'DC', 'CIN003', 'STUDENT GAMMA', 'gamma@example.edu', '9800000003']
        ]
      }
    ]
  },

  revalApplications: {
    filename: 'Revaluation_Application_Reports_Template.xlsx',
    title: 'Revaluation Process — Application Report Template',
    overview: 'Used for both Odd Semester (1,3,5) and Even Semester Camp Valuation (2,4,6). Only paid/completed rows are processed.',
    sheets: [
      {
        name: 'Reval_Applications',
        columns: [
          { header: 'PRN', required: 'Yes', format: 'Text (@)', description: 'Student Permanent Registration Number (matched with Result/Camp/ADES).', width: 20, asText: true },
          { header: 'Student Name', required: 'Recommended', format: 'Text', description: 'Candidate full name.', width: 22 },
          { header: 'Seat Number', required: 'Optional', format: 'Text', description: 'Exam register/seat number (populated from ADES if blank).', width: 16 },
          { header: 'Course Code', required: 'Yes', format: 'Text Code', description: 'Course/Paper code applied for revaluation.', width: 18 },
          { header: 'Course Name', required: 'Optional', format: 'Text', description: 'Paper title.', width: 32 },
          { header: 'TransactionStatus', required: 'Yes', format: 'PAID / Success', description: 'Payment status of revaluation application.', width: 18 },
          { header: 'Application Type', required: 'Optional', format: 'Revaluation / Scrutiny', description: 'Type of post-exam request.', width: 20 }
        ],
        rows: [
          ['20250126001001', 'ANANYA KRISHNAN', 'AA25ENG001', 'KU1DSCENG101', 'Introduction to Literature', 'PAID', 'Revaluation'],
          ['20250126001002', 'MUHAMMED RASHID', 'BB25COM002', 'KU1DSCCOM101', 'Financial Accounting', 'PAID', 'Revaluation'],
          ['20250126001003', 'SREELAKSHMI P', 'CC25PSY003', 'KU1DSCPSY101', 'Foundations of Psychology', 'PAID', 'Scrutiny']
        ]
      }
    ]
  },

  revalOddResult: {
    filename: 'Revaluation_Odd_Sem_Result_Sheet_Template.xlsx',
    title: 'Revaluation Process — Odd Semester (1, 3, 5) Result Sheet Template',
    overview: 'Single Result Sheet for Odd Semesters. Filter expects Assessment Method = ESE and Assessment Type = TH.',
    sheets: [
      {
        name: 'Odd_Sem_Result',
        columns: [
          { header: 'PRN', required: 'Yes', format: 'Text (@)', description: 'Student PRN matching Application Report.', width: 20, asText: true },
          { header: 'Seat Number', required: 'Recommended', format: 'Text', description: 'Exam Register/Seat Number.', width: 16 },
          { header: 'Student Name', required: 'Recommended', format: 'Text', description: 'Candidate full name.', width: 22 },
          { header: 'Course Code', required: 'Yes', format: 'Text Code', description: 'Course/Paper code matching Application Report.', width: 18 },
          { header: 'Course Name', required: 'Optional', format: 'Text', description: 'Paper title.', width: 32 },
          { header: 'Assessment Method', required: 'Yes', format: 'ESE', description: 'Must be ESE for odd-sem theory revaluation.', width: 18 },
          { header: 'Assessment Type', required: 'Yes', format: 'TH', description: 'Must be TH for odd-sem theory revaluation.', width: 16 },
          { header: 'Max Marks', required: 'Optional', format: 'Number', description: 'Maximum ESE Theory marks.', width: 12 },
          { header: 'Marks', required: 'Yes', format: 'Number', description: 'Original ESE Theory marks obtained.', width: 12 }
        ],
        rows: [
          ['20250126001001', 'AA25ENG001', 'ANANYA KRISHNAN', 'KU1DSCENG101', 'Introduction to Literature', 'ESE', 'TH', 50, 18],
          ['20250126001002', 'BB25COM002', 'MUHAMMED RASHID', 'KU1DSCCOM101', 'Financial Accounting', 'ESE', 'TH', 50, 22],
          ['20250126001003', 'CC25PSY003', 'SREELAKSHMI P', 'KU1DSCPSY101', 'Foundations of Psychology', 'ESE', 'TH', 50, 14]
        ]
      }
    ]
  },

  revalEvenCamp: {
    filename: 'Revaluation_Even_Sem_Camp_Report_Template.xlsx',
    title: 'Revaluation Process — Even Semester (2, 4, 6) Camp Report Template',
    overview: 'Camp valuation report. If Match_Status exists, strictly rows with "Exact Match" are matched. B_Faculty maps to User Details Faculty Index.',
    sheets: [
      {
        name: 'Camp_Report',
        columns: [
          { header: 'Match_Status', required: 'Yes (if present)', format: 'Exact Match', description: 'Strictly "Exact Match" rows are included in final output.', width: 16 },
          { header: 'PRN', required: 'Yes (or Seat No)', format: 'Text (@)', description: 'Student PRN.', width: 20, asText: true },
          { header: 'Seat Number', required: 'Recommended', format: 'Text', description: 'Candidate Register/Seat Number.', width: 16 },
          { header: 'Student Name', required: 'Optional', format: 'Text', description: 'Candidate name.', width: 22 },
          { header: 'Course Code', required: 'Yes', format: 'Text Code', description: 'Course/Paper code.', width: 18 },
          { header: 'B_Course Code', required: 'Optional', format: 'Text Code', description: 'Camp course code alias if different.', width: 18 },
          { header: 'B_Faculty', required: 'Recommended', format: 'Text (Faculty Index)', description: 'Evaluator Faculty Index (matched to User Details to populate College/Name/Mobile/Email).', width: 18 },
          { header: 'Camp Name', required: 'Optional', format: 'Text', description: 'Centralized Valuation Camp name.', width: 26 },
          { header: 'Original Marks', required: 'Optional', format: 'Number', description: 'Initial evaluation mark.', width: 14 },
          { header: 'Revaluation Marks', required: 'Optional', format: 'Number', description: 'Camp revaluation mark.', width: 16 }
        ],
        rows: [
          ['Exact Match', '20250126001001', 'AA25ENG001', 'ANANYA KRISHNAN', 'KU2DSCENG101', 'KU2DSCENG101', '99ENG0001', 'Kannur CV Camp', 18, 24],
          ['Exact Match', '20250126001002', 'BB25COM002', 'MUHAMMED RASHID', 'KU2DSCCOM101', 'KU2DSCCOM101', '99COM0001', 'Payyannur CV Camp', 22, 29],
          ['Exact Match', '20250126001003', 'CC25PSY003', 'SREELAKSHMI P', 'KU2DSCPSY101', 'KU2DSCPSY101', '99PSY0001', 'Thalassery CV Camp', 14, 15]
        ]
      }
    ]
  },

  revalAdesMap: {
    filename: 'Revaluation_ADES_Register_Number_Template.xlsx',
    title: 'Revaluation Process — ADES PRN to Seat / Register Number Mapping Template',
    overview: 'Optional ADES export to map PRN numbers to Exam Seat / Register numbers in Even Semester Camp Valuation.',
    sheets: [
      {
        name: 'ADES_Seat_Mapping',
        columns: [
          { header: 'PRN', required: 'Yes', format: 'Text (@)', description: 'Student Permanent Registration Number.', width: 22, asText: true },
          { header: 'Seat Number', required: 'Yes', format: 'Text', description: 'Examination Seat / Register Number inserted next to PRN.', width: 18 },
          { header: 'Student Name', required: 'Optional', format: 'Text', description: 'Student full name.', width: 24 },
          { header: 'Program Term Name', required: 'Optional', format: 'Text', description: 'Semester term reference.', width: 38 }
        ],
        rows: [
          ['20250126001001', 'AA25ENG001', 'ANANYA KRISHNAN', 'BA English - SEMESTER II'],
          ['20250126001002', 'BB25COM002', 'MUHAMMED RASHID', 'BCom Finance - SEMESTER II'],
          ['20250126001003', 'CC25PSY003', 'SREELAKSHMI P', 'FYIMP Clinical Psychology - SEMESTER II']
        ]
      }
    ]
  },

  adesMainMarks: {
    filename: 'ADES_Student_Marks_Source_Template.xlsx',
    title: 'ADES Result Calculator / Pass Simulation — Main Source Template',
    overview: 'Standard ADES marks workbook containing ESE and CE components per student & course (one row per student-course-assessment component).',
    sheets: [
      {
        name: 'ADES_Marks_Source',
        columns: [
          { header: 'Faculty', required: 'Recommended', format: 'Text', description: 'College or Faculty index/code.', width: 18 },
          { header: 'Program Term Name', required: 'Yes', format: 'Text', description: 'Full programme semester term name.', width: 42 },
          { header: 'Seat Number', required: 'Yes', format: 'Text', description: 'Student exam register/seat number.', width: 16 },
          { header: 'PRN', required: 'Yes', format: 'Text (@)', description: 'Permanent Registration Number.', width: 20, asText: true },
          { header: 'Student Name', required: 'Yes', format: 'Text', description: 'Student full name.', width: 22 },
          { header: 'Course Code', required: 'Yes', format: 'Text Code', description: 'Course/Paper code (e.g. KU05DSCANT301).', width: 16 },
          { header: 'Course Name', required: 'Yes', format: 'Text', description: 'Course title.', width: 28 },
          { header: 'Assessment Method', required: 'Yes', format: 'ESE / CE', description: 'Assessment method (ESE or CE).', width: 16 },
          { header: 'Assessment Type', required: 'Yes', format: 'TH / PR', description: 'Component type (Theory TH or Practical PR).', width: 14 },
          { header: 'AT Max Marks', required: 'Yes', format: 'Number', description: 'Maximum marks for this component.', width: 14 },
          { header: 'AT Min Marks', required: 'Optional', format: 'Number', description: 'Minimum pass marks if specified.', width: 14 },
          { header: 'Marks', required: 'Yes', format: 'Number / AB', description: 'Marks obtained by student (or AB for absent).', width: 14 },
          { header: 'ESE Overall Max', required: 'Optional', format: 'Number', description: 'Combined ESE max marks.', width: 16 },
          { header: 'CE Overall Max', required: 'Optional', format: 'Number', description: 'Combined CE max marks.', width: 16 },
          { header: 'Course Overall Max', required: 'Yes', format: 'Number', description: 'Total course maximum marks (ESE + CE).', width: 18 }
        ],
        rows: [
          ['330', 'Bachelor of Arts in English-Regular-FYUGP-2025-BA Year I SEMESTER I', 'AA25ENG001', '20250126001001', 'ANANYA KRISHNAN', 'KU1DSCENG101', 'Introduction to Literature', 'ESE', 'TH', 50, 15, 32, 50, 25, 75],
          ['330', 'Bachelor of Arts in English-Regular-FYUGP-2025-BA Year I SEMESTER I', 'AA25ENG002', '20250126001002', 'ARJUN MENON', 'KU1DSCENG101', 'Introduction to Literature', 'ESE', 'TH', 50, 15, 13, 50, 25, 75],
          ['358', 'Bachelor of Science in Chemistry-Regular-FYUGP-2025-BSc Year I SEMESTER I', 'BB25CHE003', '20250126001003', 'DEVIKA NAIR', 'KU1DSCCHE101', 'General Chemistry', 'ESE', 'PR', 20, 6, 16, 70, 30, 100]
        ]
      }
    ]
  },

  adesAbsent: {
    filename: 'absent_report_template.xlsx',
    title: 'ADES Absent Mark Entry — Exception Report Template',
    overview: 'List candidates marked absent during mark entry or exam attendance so they are accurately flagged in result calculation and pass simulation.',
    sheets: [
      {
        name: 'Absent_Template',
        columns: [
          { header: 'Student Name', required: 'Yes', format: 'Text', description: 'Student full name.', width: 20 },
          { header: 'PRN', required: 'Yes', format: 'Text (@)', description: 'Student PRN matching ADES marks sheet.', width: 20, asText: true },
          { header: 'Seat Number', required: 'Recommended', format: 'Text', description: 'Exam Seat/Register Number.', width: 15 },
          { header: 'Program Name', required: 'Optional', format: 'Text', description: 'Programme name.', width: 32 },
          { header: 'Program Branch', required: 'Optional', format: 'Text', description: 'Discipline/Branch.', width: 16 },
          { header: 'Program Pattern', required: 'Optional', format: 'Text', description: 'Scheme pattern (e.g. FYUGP-2025).', width: 14 },
          { header: 'Program Part Name', required: 'Optional', format: 'Text', description: 'Year/Part name.', width: 16 },
          { header: 'Program Term Name', required: 'Optional', format: 'Text', description: 'Semester term name.', width: 16 },
          { header: 'Specialization', required: 'Optional', format: 'Text', description: 'Specialization if any.', width: 14 },
          { header: 'College Code', required: 'Recommended', format: 'Text', description: 'College code.', width: 12 },
          { header: 'College Name', required: 'Optional', format: 'Text', description: 'College name.', width: 26 },
          { header: 'Course Code', required: 'Yes', format: 'Text Code', description: 'Course code where student is absent.', width: 16 },
          { header: 'Course Name', required: 'Optional', format: 'Text', description: 'Course title.', width: 24 },
          { header: 'TLM', required: 'Optional', format: 'Lec / Lab / Lec-Lab', description: 'Teaching learning method.', width: 12 },
          { header: 'AM', required: 'Yes', format: 'ESE / CE', description: 'Assessment Method (ESE or CE).', width: 10 },
          { header: 'AT', required: 'Yes', format: 'TH / PR', description: 'Assessment Type (TH or PR).', width: 10 },
          { header: 'Absent Status (categorized as)', required: 'Yes', format: 'Text', description: 'Reason/category of absence.', width: 28 }
        ],
        rows: [
          ['STUDENT ALPHA', '2099010000000001', 'AA99ARTS001', 'Bachelor of Arts in Sample Studies', 'Humanities', 'FYUGP-2099', 'BA Year II', 'SEMESTER IV', '', 'AA', 'Alpha Arts College', 'XT9DSCSAM101', 'Introduction to Sample', 'Lec-Lab', 'ESE', 'TH', 'Marked Absent During Mark Entry'],
          ['STUDENT BETA', '2099010000000002', 'BB99COMM002', 'Bachelor of Commerce (Sample)', 'Commerce', 'FYUGP-2099', 'BCom Year II', 'SEMESTER IV', '', 'BB', 'Beta Commerce College', 'XT9DSCSAM201', 'Financial Accounting', 'Lec', 'ESE', 'TH', 'Absent in Theory Examination'],
          ['STUDENT GAMMA', '2099010000000003', 'CC99SCI003', 'Bachelor of Science (Sample)', 'Science', 'FYUGP-2099', 'BSc Year II', 'SEMESTER IV', '', 'CC', 'Gamma Science College', 'XT9DSCSAM301', 'Applied Chemistry Lab', 'Lab', 'ESE', 'PR', 'Absent in Practical Examination']
        ]
      }
    ]
  },

  adesMalpractice: {
    filename: 'malpractice_report_template.xlsx',
    title: 'ADES Malpractice Record Entry — Exception Report Template',
    overview: 'List candidates with Unfair Means / Malpractice entries so their results are properly withheld/flagged.',
    sheets: [
      {
        name: 'Malpractice_Template',
        columns: [
          { header: 'Student Name', required: 'Yes', format: 'Text', description: 'Student full name.', width: 20 },
          { header: 'PRN', required: 'Yes', format: 'Text (@)', description: 'Student PRN.', width: 20, asText: true },
          { header: 'Seat Number', required: 'Recommended', format: 'Text', description: 'Exam Seat Number.', width: 15 },
          { header: 'Program Name', required: 'Optional', format: 'Text', description: 'Programme name.', width: 28 },
          { header: 'Program Branch', required: 'Optional', format: 'Text', description: 'Branch/Discipline.', width: 14 },
          { header: 'Program Pattern', required: 'Optional', format: 'Text', description: 'Pattern.', width: 14 },
          { header: 'Program Part Name', required: 'Optional', format: 'Text', description: 'Part name.', width: 14 },
          { header: 'Program Term Name', required: 'Optional', format: 'Text', description: 'Term name.', width: 14 },
          { header: 'Specialization', required: 'Optional', format: 'Text', description: 'Specialization.', width: 14 },
          { header: 'College Code', required: 'Optional', format: 'Text', description: 'College code.', width: 12 },
          { header: 'College Name', required: 'Optional', format: 'Text', description: 'College name.', width: 24 },
          { header: 'Course Code', required: 'Yes', format: 'Text Code', description: 'Course code involved.', width: 16 },
          { header: 'Center Name', required: 'Optional', format: 'Text', description: 'Center code/name.', width: 14 },
          { header: 'Venue Name', required: 'Optional', format: 'Text', description: 'Exam venue name.', width: 24 },
          { header: 'Course Name', required: 'Optional', format: 'Text', description: 'Course title.', width: 24 },
          { header: 'TLM', required: 'Optional', format: 'Lec / Lab / Lec-Lab', description: 'TLM.', width: 12 },
          { header: 'AM', required: 'Yes', format: 'ESE / CE', description: 'Assessment Method.', width: 10 },
          { header: 'AT', required: 'Yes', format: 'TH / PR', description: 'Assessment Type.', width: 10 },
          { header: 'Status (e.g., Unresolved, Resolved, SPC, CPC,NP)', required: 'Yes', format: 'Text Code', description: 'Disciplinary status (e.g. Unresolved, EHB, SPC).', width: 24 },
          { header: 'Description / Remarks', required: 'Optional', format: 'Text', description: 'Case remarks.', width: 24 },
          { header: 'UM Marked Date', required: 'Optional', format: 'DD/MM/YYYY', description: 'Date reported.', width: 14, asText: true }
        ],
        rows: [
          ['STUDENT ALPHA', '2099010000000001', 'BB99COMM001', 'Bachelor of Commerce (Sample)', 'Commerce', 'FYUGP-2099', 'BCom Year II', 'SEMESTER IV', '', 'BB', 'Beta Commerce College', 'XT9DSCSAM201', '1', 'Beta Commerce College', 'Sample Studies', 'Lec-Lab', 'ESE', 'TH', 'EHB', 'malpractice sample entry', '01/01/2099'],
          ['STUDENT BETA', '2099010000000002', 'AA99ARTS002', 'Bachelor of Arts (Sample)', 'Humanities', 'FYUGP-2099', 'BA Year II', 'SEMESTER IV', '', 'AA', 'Alpha Arts College', 'XT9DSCSAM102', '2', 'Alpha Arts College', 'Literary Theory', 'Lec', 'ESE', 'TH', 'Unresolved', 'suspected copying in hall', '02/01/2099'],
          ['STUDENT GAMMA', '2099010000000003', 'CC99SCI003', 'Bachelor of Science (Sample)', 'Science', 'FYUGP-2099', 'BSc Year II', 'SEMESTER IV', '', 'CC', 'Gamma Science College', 'XT9DSCSAM302', '3', 'Gamma Science College', 'Physics Mechanics', 'Lec', 'ESE', 'TH', 'SPC', 'reported by invigilator', '03/01/2099']
        ]
      }
    ]
  },

  adesHeldback: {
    filename: 'heldback_report_template.xlsx',
    title: 'ADES Heldback Record Entry — Exception Report Template',
    overview: 'List term-level or paper-level heldback candidates (e.g. APC / attendance condonation / fee heldback).',
    sheets: [
      {
        name: 'Heldback_Template',
        columns: [
          { header: 'Seat Number', required: 'Yes', format: 'Text', description: 'Candidate Seat/Register Number.', width: 16 },
          { header: 'PRN', required: 'Yes', format: 'Text (@)', description: 'Student PRN.', width: 20, asText: true },
          { header: 'Reason', required: 'Yes', format: 'Text', description: 'Heldback reason (e.g. APC WITHIN CONDONABLE LIMIT).', width: 32 },
          { header: 'Assessment Type', required: 'Yes', format: 'Heldback at term-level / TH / PR', description: 'Scope of heldback.', width: 22 },
          { header: 'College Code', required: 'Optional', format: 'Text', description: 'College code.', width: 14 },
          { header: 'Student Name', required: 'Yes', format: 'Text', description: 'Student full name.', width: 22 },
          { header: 'Paper', required: 'Yes', format: 'Course Code or Heldback at term-level', description: 'Specific course code or "Heldback at term-level".', width: 26 },
          { header: 'College Name', required: 'Optional', format: 'Text', description: 'College name.', width: 26 },
          { header: 'Teaching Learning Method', required: 'Optional', format: 'Lec / Lab / Heldback at term-level', description: 'TLM or term-level marker.', width: 24 },
          { header: 'Assessment Method', required: 'Optional', format: 'ESE / CE / Heldback at term-level', description: 'Assessment Method or term-level marker.', width: 24 }
        ],
        rows: [
          ['AA99ARTS001', '2099010000000001', 'APC WITHIN CONDONABLE LIMIT', 'Heldback at term-level', 'AA', 'STUDENT ALPHA', 'Heldback at term-level', 'Alpha Arts College', 'Heldback at term-level', 'Heldback at term-level'],
          ['BB99COMM001', '2099010000000002', 'Paper Heldback', 'TH', 'BB', 'STUDENT BETA', 'XT9DSCSAM201', 'Beta Commerce College', 'Lec', 'ESE'],
          ['CC99SCI003', '2099010000000003', 'Attendance Shortage Pending Fee', 'Heldback at term-level', 'CC', 'STUDENT GAMMA', 'Heldback at term-level', 'Gamma Science College', 'Heldback at term-level', 'Heldback at term-level']
        ]
      }
    ]
  },

  adesModeration: {
    filename: 'course_moderation_template.xlsx',
    title: 'ADES Course-Wise Moderation Rules Template',
    overview: 'Define maximum moderation marks per Course Code (e.g. 0 to 10). Pre-fills currently loaded courses or 3 sample course codes.',
    sheets: [
      {
        name: 'Course_Moderation_Template',
        columns: [
          { header: 'Course Code', required: 'Yes', format: 'Text Code', description: 'Exact Course Code from the ADES marks workbook.', width: 24 },
          { header: 'Current Moderation Marks', required: 'Yes', format: 'Number (0 - 15)', description: 'Maximum moderation marks permitted for this course.', width: 26 }
        ],
        rows: [
          ['KU1DSCENG101', 3],
          ['KU1DSCCOM101', 5],
          ['KU1DSCCHE101', 2]
        ]
      }
    ]
  },

  adesPrevReport: {
    filename: 'Previous_Event_ADES_Baseline_Template.xlsx',
    title: 'ADES Supplementary Calculator — Previous Event Baseline Report Template',
    overview: 'Upload the baseline regular/previous event ADES marks sheet so previously passed papers and marks are carried forward accurately.',
    sheets: [
      {
        name: 'PreviousEventMarks',
        columns: [
          { header: 'Faculty', required: 'Recommended', format: 'Text', description: 'Faculty name.', width: 22 },
          { header: 'Program Term Name', required: 'Yes', format: 'Text', description: 'Programme semester term name.', width: 26 },
          { header: 'Course Code', required: 'Yes', format: 'Text Code', description: 'Course/Paper code.', width: 16 },
          { header: 'Course Name', required: 'Recommended', format: 'Text', description: 'Course title.', width: 28 },
          { header: 'Seat Number', required: 'Yes', format: 'Text', description: 'Candidate Seat/Register Number.', width: 16 },
          { header: 'PRN', required: 'Yes', format: 'Text (@)', description: 'Student PRN.', width: 20, asText: true },
          { header: 'ESE - PR Max', required: 'Optional', format: 'Number', description: 'ESE Practical max marks.', width: 12 },
          { header: 'ESE - PR Min', required: 'Optional', format: 'Number', description: 'ESE Practical min marks.', width: 12 },
          { header: 'ESE - PR Obtained', required: 'Optional', format: 'Number', description: 'ESE Practical marks obtained.', width: 16 },
          { header: 'ESE - TH Max', required: 'Yes', format: 'Number', description: 'ESE Theory max marks.', width: 12 },
          { header: 'ESE - TH Min', required: 'Optional', format: 'Number', description: 'ESE Theory min marks.', width: 12 },
          { header: 'ESE - TH Obtained', required: 'Yes', format: 'Number', description: 'ESE Theory marks obtained.', width: 16 },
          { header: 'ESE - Max', required: 'Yes', format: 'Number', description: 'Combined ESE max marks.', width: 12 },
          { header: 'ESE - Min', required: 'Optional', format: 'Number', description: 'Combined ESE min marks.', width: 12 },
          { header: 'ESE Overall', required: 'Yes', format: 'Number', description: 'Combined ESE obtained marks.', width: 12 },
          { header: 'CE - PR Max', required: 'Optional', format: 'Number', description: 'CE Practical max marks.', width: 12 },
          { header: 'CE - PR Min', required: 'Optional', format: 'Number', description: 'CE Practical min marks.', width: 12 },
          { header: 'CE - PR Obtained', required: 'Optional', format: 'Number', description: 'CE Practical obtained marks.', width: 15 },
          { header: 'CE - TH Max', required: 'Yes', format: 'Number', description: 'CE Theory max marks.', width: 12 },
          { header: 'CE - TH Min', required: 'Optional', format: 'Number', description: 'CE Theory min marks.', width: 12 },
          { header: 'CE - TH Obtained', required: 'Yes', format: 'Number', description: 'CE Theory obtained marks.', width: 15 },
          { header: 'CE - Max', required: 'Yes', format: 'Number', description: 'Combined CE max marks.', width: 12 },
          { header: 'CE - Min', required: 'Optional', format: 'Number', description: 'Combined CE min marks.', width: 12 },
          { header: 'CE Overall Marks', required: 'Yes', format: 'Number', description: 'Combined CE obtained marks.', width: 15 },
          { header: 'Overall Maximum', required: 'Yes', format: 'Number', description: 'Course total max marks.', width: 15 },
          { header: 'Overall Minimum', required: 'Yes', format: 'Number', description: 'Course total min passing marks.', width: 15 },
          { header: 'Course Overall Marks', required: 'Yes', format: 'Number', description: 'Combined ESE + CE marks obtained.', width: 18 },
          { header: 'Course Pass/Fail', required: 'Yes', format: 'Pass / Fail', description: 'Previous course pass/fail status.', width: 14 },
          { header: 'ADEC Code', required: 'Optional', format: 'Text Code', description: 'College code.', width: 12 },
          { header: 'ADEC Name', required: 'Optional', format: 'Text', description: 'College name.', width: 26 }
        ],
        rows: [
          ['Faculty of Science', 'B.Sc. Semester II', 'XT9DSCSAM101', 'Introduction to Computing', 'AA99SCI001', '2099010000000001', 25, 8, 20, 50, 15, 28, 75, 23, 48, 25, 0, 18, 0, 0, 0, 25, 0, 18, 100, 35, 66, 'Pass', 'AA', 'Alpha Science College'],
          ['Faculty of Commerce', 'B.Com. Semester II', 'XT9DSCSAM102', 'Principles of Accounting', 'BB99COM002', '2099010000000002', 0, 0, 0, 75, 23, 18, 75, 23, 18, 0, 0, 0, 25, 0, 19, 25, 0, 19, 100, 35, 37, 'Fail', 'BB', 'Beta Commerce College'],
          ['Faculty of Humanities', 'B.A. Semester II', 'XT9DSCSAM103', 'Modern World History', 'CC99ART003', '2099010000000003', 0, 0, 0, 50, 15, 24, 50, 15, 24, 0, 0, 0, 25, 0, 20, 25, 0, 20, 75, 27, 44, 'Pass', 'CC', 'Gamma Arts College']
        ]
      }
    ]
  },

  adesGazette: {
    filename: 'University_Result_Gazette_Template.xlsx',
    title: 'ADES Supplementary Calculator — University Result Gazette Template',
    overview: 'Synthetic sample Gazette structure used to look up prior reappear paper codes and pass status.',
    sheets: [
      {
        name: 'ResultGazette_Template',
        columns: [
          { header: 'TermUID', required: 'Recommended', format: 'Numeric ID', description: 'Term UID.', width: 10 },
          { header: 'Exam Event', required: 'Recommended', format: 'Text', description: 'Examination session label.', width: 18 },
          { header: 'Program Full Name', required: 'Optional', format: 'Text', description: 'Full portal programme name.', width: 42 },
          { header: 'Program Name', required: 'Optional', format: 'Text', description: 'Degree short name.', width: 22 },
          { header: 'Program Code', required: 'Optional', format: 'Text Code', description: 'Programme code.', width: 18 },
          { header: 'Branch Desc', required: 'Optional', format: 'Text', description: 'Discipline.', width: 16 },
          { header: 'Program Part Name', required: 'Optional', format: 'Text', description: 'Part title.', width: 26 },
          { header: 'Program Part Abbrevation', required: 'Optional', format: 'Text', description: 'Year/Part abbreviation.', width: 16 },
          { header: 'Program Part Term', required: 'Optional', format: 'Text', description: 'Semester term.', width: 14 },
          { header: 'Name of Student', required: 'Yes', format: 'Text', description: 'Candidate full name.', width: 22 },
          { header: 'PRN-Permanent Registration Number', required: 'Yes', format: 'Text (@)', description: 'Student 16-digit PRN.', width: 22, asText: true },
          { header: 'College Code', required: 'Recommended', format: 'Text', description: 'College code.', width: 12 },
          { header: 'College Name', required: 'Optional', format: 'Text', description: 'College name.', width: 32 },
          { header: 'Examination Seat Number', required: 'Yes', format: 'Text', description: 'Register / Seat number.', width: 18 },
          { header: 'RESULT STATUS', required: 'Yes', format: 'Pass / Fail / Withheld', description: 'Overall gazette result status.', width: 14 },
          { header: 'Reappear Paper Codes', required: 'Optional', format: 'Comma-separated Codes', description: 'Courses where candidate must reappear.', width: 28 },
          { header: 'No of Fail Subjects', required: 'Optional', format: 'Integer', description: 'Count of failed courses.', width: 16 },
          { header: 'Grand Total', required: 'Optional', format: 'Number', description: 'Total marks.', width: 12 },
          { header: 'Grade', required: 'Optional', format: 'Letter Grade', description: 'Overall grade.', width: 10 },
          { header: 'SGPA', required: 'Optional', format: 'Decimal', description: 'Semester GPA.', width: 10 },
          { header: 'Result Declaration Date', required: 'Optional', format: 'DD/MM/YYYY', description: 'Result date.', width: 16, asText: true }
        ],
        rows: [
          ['80', 'April 2025 (CT)', 'Bachelor of Commerce(with Credits)-Regular-FYUGP-2024-Commerce', 'Bachelor of Commerce', 'COM_BCOM', 'Commerce', 'FIRST YEAR BACHELOR OF COMMERCE', 'BCom Year I', 'SEMESTER II', 'STUDENT ALPHA', '2099012600010001', 'AA', 'Alpha Arts and Science College', 'AA24COMR001', 'Fail', 'KU2DSCBBA103', '1', 296, 'F', '5.00', '30/12/2025'],
          ['80', 'April 2025 (CT)', 'Bachelor of Commerce(with Credits)-Regular-FYUGP-2024-Commerce', 'Bachelor of Commerce', 'COM_BCOM', 'Commerce', 'FIRST YEAR BACHELOR OF COMMERCE', 'BCom Year I', 'SEMESTER II', 'STUDENT BETA', '2099012600010002', 'BB', 'Beta Commerce College', 'BB24COMR002', 'Pass', '', '0', 321, 'B', '6.24', '30/12/2025'],
          ['80', 'April 2025 (CT)', 'Bachelor of Commerce(with Credits)-Regular-FYUGP-2024-Commerce', 'Bachelor of Commerce', 'COM_BCOM', 'Commerce', 'FIRST YEAR BACHELOR OF COMMERCE', 'BCom Year I', 'SEMESTER II', 'STUDENT GAMMA', '2099012600010003', 'CC', 'Gamma Arts College', 'CC24COMR003', 'Fail', 'KU2DSCBBA103,KU2DSCCOM105', '2', 265, 'F', '4.14', '30/12/2025']
        ]
      }
    ]
  },

  affiliatedProgramme: {
    filename: 'Affiliated_Programs_Template.xlsx',
    title: 'Affiliated Programmes & Courses Breakdown — Source Template',
    overview: 'List College/ADEC rows with comma-separated (CourseCode) Course Name pairs to explode into Course Breakdown reports.',
    sheets: [
      {
        name: 'Affiliated_Programs',
        columns: [
          { header: 'ADEC Code', required: 'Yes', format: 'Text Code', description: 'College / Affiliated Center code.', width: 14 },
          { header: 'ADEC Name', required: 'Yes', format: 'Text', description: 'College / Affiliated Center name.', width: 38 },
          { header: 'Program Code', required: 'Yes', format: 'Text Code', description: 'Programme short code.', width: 16 },
          { header: 'Program Term', required: 'Yes', format: 'Text', description: 'Year / Semester term.', width: 22 },
          { header: 'Course Details', required: 'Yes', format: '(CODE) Title, (CODE2) Title2', description: 'Comma-separated list of (CourseCode) Course Title entries.', width: 72 }
        ],
        rows: [
          ['CC01', 'Alpha Arts and Science College', 'UGART', 'Year 1 / SEMESTER 1', '(XT01DSCART101) Principles of Literary Criticism, (XT01AECENG101) Academic English, (XT01VACENV101) Environmental Studies'],
          ['CC01', 'Alpha Arts and Science College', 'UGART', 'Year 1 / SEMESTER 2', '(XT02DSCART102) Cultural Studies and Society, (XT02MDCHIS101) World History'],
          ['CC02', 'Beta Commerce Academy', 'UGCOM', 'Year 1 / SEMESTER 1', '(XT01DSCCOM101) Financial Accounting Principles, (XT01DSCCOM102) Business Management, (XT01SEC01) Modern Office Tools']
        ]
      }
    ]
  },

  examScheduleCommon: {
    filename: 'Exam_Schedule_Input_Template.xlsx',
    title: 'Examination Schedule Input Template (QP Statement / QP Label / Venue Email)',
    overview: 'Standard examination schedule sheet containing Exam Date, Timings, Venue Code/Name, Course Code/Name, and Candidate Count.',
    sheets: [
      {
        name: 'Exam_Schedule',
        columns: [
          { header: 'Exam Date', required: 'Yes', format: 'DD/MM/YYYY or YYYY-MM-DD', description: 'Date of examination.', width: 16, asText: true },
          { header: 'Course Start Time', required: 'Recommended', format: 'HH:MM AM/PM', description: 'Exam start time (e.g. 10:00 AM).', width: 18 },
          { header: 'Course End Time', required: 'Recommended', format: 'HH:MM AM/PM', description: 'Exam end time (e.g. 12:00 PM).', width: 18 },
          { header: 'Venue Code', required: 'Yes', format: 'Text Code', description: 'Examination center/venue code (e.g. GB, PP).', width: 14 },
          { header: 'Venue Name', required: 'Yes', format: 'Text', description: 'Full examination venue / college name.', width: 38 },
          { header: 'Course Code', required: 'Yes', format: 'Text Code', description: 'Subject/QP course code.', width: 18 },
          { header: 'Course Name', required: 'Yes', format: 'Text', description: 'Subject/QP course name.', width: 34 },
          { header: 'Student Count', required: 'Yes', format: 'Integer', description: 'Total registered candidates in that venue & course.', width: 15 }
        ],
        rows: [
          ['18/12/2026', '10:00 AM', '12:00 PM', 'GB', 'Government Brennen College, Thalassery', 'KU3DSCENG201', 'British Literature: 19th Century', 64],
          ['18/12/2026', '10:00 AM', '12:00 PM', 'PP', 'Payyannur College, Payyannur', 'KU3DSCCOM201', 'Corporate Accounting', 82],
          ['19/12/2026', '01:30 PM', '03:30 PM', 'GS', 'Govt College Kasargod, Kasargod', 'KU3DSCCHE201', 'Organic Chemistry II', 45]
        ]
      }
    ]
  },

  venueEmailDirectory: {
    filename: 'College_Email_Directory_Template.xlsx',
    title: 'College Email Directory Template',
    overview: 'Upload official verification/QP dispatch email addresses mapped to College Code and Venue/College Name.',
    sheets: [
      {
        name: 'College_Email_Directory',
        columns: [
          { header: 'College Code', required: 'Yes', format: 'Text Code', description: 'College/Center short code (e.g. SC1, GB).', width: 16 },
          { header: 'College Name', required: 'Yes', format: 'Text', description: 'Official College / Examination Venue name.', width: 42 },
          { header: 'Email ID', required: 'Yes', format: 'Email', description: 'Official verified institutional email address.', width: 36 }
        ],
        rows: [
          ['SC1', 'Sample Center One', 'principal.one@example.edu'],
          ['SC2', 'Sample Center Two', 'principal.two@example.edu'],
          ['SC3', 'Sample Center Three', 'principal.three@example.edu']
        ]
      }
    ]
  },

  courseWisePreExam: {
    filename: 'CourseWise_PreExam_Template.xlsx',
    title: 'Course-Wise Venue-Date Allocation — Source 1 (Pre-Exam) Template',
    overview: 'Pre-Exam venue registration counts matched by Course Code against Source 2 (Timetable).',
    sheets: [
      {
        name: 'Pre_Exam_Registrations',
        columns: [
          { header: 'Venue Code', required: 'Yes', format: 'Text Code', description: 'Examination center code.', width: 14 },
          { header: 'Venue Name', required: 'Yes', format: 'Text', description: 'Examination center full name.', width: 38 },
          { header: 'Course Code', required: 'Yes', format: 'Text Code', description: 'Registered Course Code (matches Timetable Sheet).', width: 18 },
          { header: 'Course Name', required: 'Yes', format: 'Text', description: 'Course/Paper title.', width: 34 },
          { header: 'Student Count', required: 'Yes', format: 'Integer', description: 'Registered student count at this venue.', width: 14 }
        ],
        rows: [
          ['GB', 'Government Brennen College, Thalassery', 'KU3DSCENG201', 'British Literature: 19th Century', 64],
          ['PP', 'Payyannur College, Payyannur', 'KU3DSCCOM201', 'Corporate Accounting', 82],
          ['GS', 'Govt College Kasargod, Kasargod', 'KU3DSCCHE201', 'Organic Chemistry II', 45]
        ]
      }
    ]
  },

  courseWiseTimetable: {
    filename: 'CourseWise_Timetable_Template.xlsx',
    title: 'Course-Wise Venue-Date Allocation — Source 2 (Timetable) Template',
    overview: 'Exam Timetable mapping each Course Code to its Exam Date and Start/End Time.',
    sheets: [
      {
        name: 'Timetable',
        columns: [
          { header: 'Course Code', required: 'Yes', format: 'Text Code', description: 'Exam Course Code (matches Pre-Exam Sheet).', width: 18 },
          { header: 'Course Name', required: 'Recommended', format: 'Text', description: 'Course/Paper title.', width: 34 },
          { header: 'Exam Date', required: 'Yes', format: 'DD/MM/YYYY', description: 'Scheduled examination date.', width: 16, asText: true },
          { header: 'Course Start Time', required: 'Yes', format: 'HH:MM AM/PM', description: 'Start time.', width: 18 },
          { header: 'Course End Time', required: 'Yes', format: 'HH:MM AM/PM', description: 'End time.', width: 18 }
        ],
        rows: [
          ['KU3DSCENG201', 'British Literature: 19th Century', '18/12/2026', '10:00 AM', '12:00 PM'],
          ['KU3DSCCOM201', 'Corporate Accounting', '19/12/2026', '10:00 AM', '12:00 PM'],
          ['KU3DSCCHE201', 'Organic Chemistry II', '20/12/2026', '01:30 PM', '03:30 PM']
        ]
      }
    ]
  },

  scheduler: {
    filename: 'Timetable_Scheduler_Enrollment_Template.xlsx',
    title: 'Timetable Scheduler — Student Enrollment Input Template',
    overview: 'Upload one or more ZIP/Excel enrollment files. Overlapping PRNs across different Paper Codes identify timetable clashes automatically.',
    sheets: [
      {
        name: 'Student_Enrollments',
        columns: [
          { header: 'Group', required: 'Optional', format: 'Text', description: 'Student cohort / class / programme group (used in Group-Based mode).', width: 22 },
          { header: 'PRN', required: 'Yes', format: 'Text (@)', description: 'Student Permanent Registration Number (detects student-level clashes).', width: 20, asText: true },
          { header: 'Student Name', required: 'Optional', format: 'Text', description: 'Student name.', width: 22 },
          { header: 'Paper Code', required: 'Yes', format: 'Text Code', description: 'Unique paper/course code to schedule.', width: 18 },
          { header: 'Paper Name', required: 'Recommended', format: 'Text', description: 'Paper/Course title.', width: 32 }
        ],
        rows: [
          ['BA English', '20250126001001', 'ANANYA KRISHNAN', 'KU1DSCENG101', 'Introduction to Literature'],
          ['BA English', '20250126001001', 'ANANYA KRISHNAN', 'KU1MDCHIS101', 'History of Kerala'],
          ['BCom Finance', '20250126001002', 'MUHAMMED RASHID', 'KU1DSCCOM101', 'Financial Accounting']
        ]
      }
    ]
  },

  sllNominal: {
    filename: 'SLL_Nominal_Roll_Input_Template.xlsx',
    title: 'SLL Nominal Roll & Signature Sheet — Input Template',
    overview: 'Upload student exam registration rows with Seat Number, Student Name, Program, Venue, and Course Code/Title.',
    sheets: [
      {
        name: 'Nominal_Roll',
        columns: [
          { header: 'Seat Number', required: 'Yes', format: 'Text', description: 'Candidate Examination Seat / Register Number.', width: 16 },
          { header: 'PRN', required: 'Recommended', format: 'Text (@)', description: 'Student PRN.', width: 20, asText: true },
          { header: 'Student Name', required: 'Yes', format: 'Text', description: 'Candidate full name.', width: 22 },
          { header: 'Program Name', required: 'Recommended', format: 'Text', description: 'Programme name.', width: 30 },
          { header: 'Venue Code', required: 'Recommended', format: 'Text Code', description: 'Examination center code.', width: 14 },
          { header: 'Venue Name', required: 'Recommended', format: 'Text', description: 'Examination center name.', width: 34 },
          { header: 'Course Code', required: 'Yes', format: 'Text Code', description: 'Registered Course/Paper code.', width: 16 },
          { header: 'Course Title', required: 'Yes', format: 'Text', description: 'Registered Course/Paper title.', width: 30 }
        ],
        rows: [
          ['AA25ENG001', '20250126001001', 'ANANYA KRISHNAN', 'FYUGP BA English', 'GB', 'Government Brennen College, Thalassery', 'KU1DSCENG101', 'Introduction to Literature'],
          ['AA25ENG002', '20250126001002', 'ARJUN MENON', 'FYUGP BA English', 'GB', 'Government Brennen College, Thalassery', 'KU1DSCENG101', 'Introduction to Literature'],
          ['BB25COM003', '20250126001003', 'MUHAMMED RASHID', 'FYUGP BCom Finance', 'PP', 'Payyannur College, Payyannur', 'KU1DSCCOM101', 'Financial Accounting']
        ]
      }
    ]
  },

  confisectionSchedule: {
    filename: 'Confisection_Exam_Source_Template.xlsx',
    title: 'Confidential Section Exam Report — 13-Column Source Template',
    overview: '13-column examination timetable/allotment export used for Bundle & QP Email Dispatch generation.',
    sheets: [
      {
        name: 'Confi_Template',
        columns: CONFIDENTIAL_SECTION_COLUMNS.map(h => ({
          header: h,
          required: 'Yes',
          format: h.includes('Date') ? 'DD/MM/YYYY' : h.includes('Student') ? 'Integer' : 'Text',
          description: `Confidential Section source field: ${h}.`,
          width: 22,
          asText: h.includes('Date')
        })),
        rows: [
          ['III Sem(R) November 2026', '1', 'Kannur', 'PP', 'Payyannur College, Payyannur', 'Bachelor of Arts in English(with Credits)', '25/11/2026', '01:30 PM', '03:30 PM', 'KU3DSCENG205', 'Migration and Border Studies', 25, '68'],
          ['III Sem(R) November 2026', '2', 'Kannur', 'GB', 'Government Brennen College, Thalassery', 'Bachelor of Arts in History(with Credits)', '26/11/2026', '10:00 AM', '12:00 PM', 'KU3DSCHIS201', 'Modern Indian History', 52, '71'],
          ['III Sem(R) November 2026', '3', 'Kasaragod', 'GS', 'Govt College Kasargod, Kasargod', 'Bachelor of Commerce(with Credits)', '27/11/2026', '01:30 PM', '03:30 PM', 'KU3DSCCOM202', 'Income Tax Law', 74, '75']
        ]
      }
    ]
  },

  dataComparison: {
    filename: 'Data_Comparison_Studio_Sample_Template.xlsx',
    title: 'Data Comparison & Reconciliation Studio — Template (Dataset A & Dataset B)',
    overview: 'Includes two sample sheets (Dataset_A and Dataset_B) keyed on Register_No with 3 rows showing Matches, Value Changes, and Unmatched rows.',
    sheets: [
      {
        name: 'Dataset_A',
        columns: [
          { header: 'Register_No', required: 'Yes', format: 'Text (@)', description: 'Primary join key column matched against Dataset B.', width: 18, asText: true },
          { header: 'Student_Name', required: 'Recommended', format: 'Text', description: 'Record label/name.', width: 24 },
          { header: 'Course_Code', required: 'Recommended', format: 'Text Code', description: 'Secondary/comparison attribute.', width: 16 },
          { header: 'Marks', required: 'Recommended', format: 'Number', description: 'Numeric field compared between A and B.', width: 12 },
          { header: 'Status', required: 'Optional', format: 'Text', description: 'Status column.', width: 14 }
        ],
        rows: [
          ['202501001', 'ANANYA KRISHNAN', 'KU1DSCENG101', 42, 'Verified'],
          ['202501002', 'MUHAMMED RASHID', 'KU1DSCCOM101', 38, 'Pending'],
          ['202501003', 'SREELAKSHMI P', 'KU1DSCPSY101', 47, 'Verified']
        ]
      },
      {
        name: 'Dataset_B',
        columns: [
          { header: 'Register_No', required: 'Yes', format: 'Text (@)', description: 'Key column matching Dataset A.', width: 18, asText: true },
          { header: 'Student_Name', required: 'Recommended', format: 'Text', description: 'Candidate name.', width: 24 },
          { header: 'Course_Code', required: 'Recommended', format: 'Text Code', description: 'Course code.', width: 16 },
          { header: 'Marks', required: 'Recommended', format: 'Number', description: 'Marks in Dataset B (row 2 shows discrepancy 44 vs 38).', width: 12 },
          { header: 'Status', required: 'Optional', format: 'Text', description: 'Status column.', width: 14 }
        ],
        rows: [
          ['202501001', 'ANANYA KRISHNAN', 'KU1DSCENG101', 42, 'Verified'],
          ['202501002', 'MUHAMMED RASHID', 'KU1DSCCOM101', 44, 'Revised'],
          ['202501004', 'ARJUN MENON', 'KU1DSCCHE101', 40, 'Verified']
        ]
      }
    ]
  },

  excelMerger: {
    filename: 'Excel_Merger_Source_Template.xlsx',
    title: 'Excel Merger — Multi-Sheet / Multi-File Input Template',
    overview: 'Merge multiple Excel files or sheets cleanly. Missing columns across files/sheets are automatically aligned.',
    sheets: [
      {
        name: 'Batch_Sheet_1',
        columns: [
          { header: 'PRN', required: 'Recommended', format: 'Text (@)', description: 'Record identifier.', width: 20, asText: true },
          { header: 'Candidate Name', required: 'Yes', format: 'Text', description: 'Candidate name.', width: 24 },
          { header: 'College Code', required: 'Yes', format: 'Text Code', description: 'College identifier.', width: 14 },
          { header: 'Marks', required: 'Optional', format: 'Number', description: 'Score/value.', width: 12 }
        ],
        rows: [
          ['20250126001001', 'ANANYA KRISHNAN', '330', 44],
          ['20250126001002', 'MUHAMMED RASHID', '358', 39],
          ['20250126001003', 'SREELAKSHMI P', '432', 48]
        ]
      }
    ]
  },

  excelSplitter: {
    filename: 'Excel_Splitter_Source_Template.xlsx',
    title: 'Excel Splitter — Input Worksheet Template',
    overview: 'Upload any spreadsheet to split into chunks by fixed row count or by unique values of a chosen header column (e.g. College Code).',
    sheets: [
      {
        name: 'Source_Records',
        columns: [
          { header: 'Register No', required: 'Yes', format: 'Text (@)', description: 'Record identifier.', width: 18, asText: true },
          { header: 'Student Name', required: 'Yes', format: 'Text', description: 'Candidate name.', width: 24 },
          { header: 'College Code', required: 'Recommended', format: 'Text Code', description: 'Group/split column (can split one file per College Code).', width: 16 },
          { header: 'Department', required: 'Optional', format: 'Text', description: 'Department or programme.', width: 24 }
        ],
        rows: [
          ['REG2025001', 'ANANYA KRISHNAN', '330', 'English'],
          ['REG2025002', 'MUHAMMED RASHID', '358', 'Commerce'],
          ['REG2025003', 'SREELAKSHMI P', '330', 'Psychology']
        ]
      }
    ]
  },

  urlShortenerBulk: {
    filename: 'URL_Shortener_Bulk_Template.xlsx',
    title: 'URL Shortener & QR Code Generator — Bulk Excel Template',
    overview: 'Upload a spreadsheet containing destination web URLs. Report Studio appends Shortened_URL and QR_Code_Link columns.',
    sheets: [
      {
        name: 'Bulk_URLs',
        columns: [
          { header: 'Label', required: 'Optional', format: 'Text', description: 'Friendly label for the link.', width: 26 },
          { header: 'Destination URL', required: 'Yes', format: 'https://...', description: 'Full web URL to shorten and encode into a QR code.', width: 48 },
          { header: 'Category', required: 'Optional', format: 'Text', description: 'Optional tag or notice group.', width: 18 }
        ],
        rows: [
          ['UG Admission Portal', 'https://admission.kannuruniversity.ac.in', 'Admissions'],
          ['FYUGP Syllabus Archive', 'https://www.kannuruniversity.ac.in/en/academics/fyugp', 'Academics'],
          ['Exam Results Portal', 'https://result.kannuruniversity.ac.in', 'Examinations']
        ]
      }
    ]
  },

  configUniversal: {
    filename: 'Report_Studio_Universal_Pipeline_Template.xlsx',
    title: 'Report Studio Universal Spreadsheet Pipeline Template',
    overview: 'Upload any Excel or CSV dataset to filter, concatenate columns, sort, deduplicate, and export.',
    sheets: [
      {
        name: 'Dataset',
        columns: [
          { header: 'Register No', required: 'Yes', format: 'Text (@)', description: 'Primary identifier.', width: 18, asText: true },
          { header: 'Student Name', required: 'Yes', format: 'Text', description: 'Student full name.', width: 24 },
          { header: 'College Code', required: 'Optional', format: 'Text', description: 'College identifier.', width: 14 },
          { header: 'College Name', required: 'Optional', format: 'Text', description: 'College full name.', width: 34 },
          { header: 'Course Code', required: 'Optional', format: 'Text Code', description: 'Course code.', width: 16 },
          { header: 'Marks', required: 'Optional', format: 'Number', description: 'Score/marks.', width: 12 }
        ],
        rows: [
          ['REG2025001', 'ANANYA KRISHNAN', '330', 'Government Brennen College, Thalassery', 'KU1DSCENG101', 84],
          ['REG2025002', 'MUHAMMED RASHID', '358', 'Govt College Kasargod, Kasargod', 'KU1DSCCOM101', 79],
          ['REG2025003', 'SREELAKSHMI P', '432', 'School of Behavioural Sciences, Mangattuparamba', 'KU1DSCPSY101', 91]
        ]
      }
    ]
  },

  userDetails: {
    filename: 'User_Details_Directory_Template.xlsx',
    title: 'User Details (Faculty Roster) Directory — Import Template',
    overview: 'Exact 7-column Kannur University faculty/user roster format matched by Faculty Index (e.g. 99COM0001) during Revaluation.',
    sheets: [
      {
        name: 'User_Details',
        columns: USER_DETAILS_HEADERS.map(h => ({
          header: h,
          required: h === 'Name' || h === 'Faculty Index' ? 'Yes' : 'Recommended',
          format: h === 'Mobile' ? '10-digit Text (@)' : h === 'Email' ? 'Email' : 'Text',
          description:
            h === 'Faculty Index'
              ? 'Unique Faculty Index (e.g. 99COM0001) matched against B_Faculty.'
              : h === 'Mobile'
              ? 'Faculty mobile number (10 digits).'
              : `Faculty directory field: ${h}.`,
          width: h === 'College Name' ? 42 : h === 'Email' ? 30 : 20,
          asText: h === 'Mobile' || h === 'College Code' || h === 'Faculty Index'
        })),
        rows: [
          ['330', 'Government Brennen College, Thalassery', 'Kannur', 'DR. ANIL KUMAR K', '9800010001', 'anil.sample@example.edu', '99ENG0001'],
          ['358', 'Govt College Kasargod, Kasargod', 'Kasaragod', 'PROF. SHAMEEMA P', '9800010002', 'shameema.sample@example.edu', '99COM0001'],
          ['432', 'School of Behavioural Sciences, Mangattuparamba', 'Kannur', 'DR. RASHMI MENON', '9800010003', 'rashmi.sample@example.edu', '99PSY0001']
        ]
      }
    ]
  },

  courseSelectionOnly: {
    filename: 'Course_Selection_Template.xlsx',
    title: 'Course Selection Without Marks',
    overview:
      'One row for each course a student selected, for example in Semester 6. Upload it with the earlier semesters to see the pathway after the selection.',
    sheets: [
      {
        name: 'Course_Selection',
        columns: [
          { header: 'PRN', required: 'Yes', format: 'Text (@)', description: 'Permanent Registration Number, the same as in the mark sheets (keep as text).', width: 20, asText: true },
          { header: 'Semester', required: 'Yes', format: '1 to 8', description: 'Semester in which the course is taken, not the one in the course code.', width: 12 },
          { header: 'Course Code', required: 'Yes', format: 'Text Code (@)', description: 'Code of the selected course.', width: 18, asText: true },
          { header: 'Course Name', required: 'Recommended', format: 'Text', description: 'Title of the selected course.', width: 40 }
        ],
        rows: [
          ['2025012600001001', 6, 'KU6DSCCOM311', 'Sample Course 1'],
          ['2025012600001001', 6, 'KU6DSECOM312', 'Sample Course 2'],
          ['2025012600001001', 6, 'KU6SECCOM313', 'Sample Course 3']
        ]
      }
    ]
  },
  studentCourseSelections: {
    filename: 'Student_Course_Marks_Upload_Template.xlsx',
    title: 'Student Course Selection & Mark Aggregator — Source Template',
    overview:
      'Exact 20-column ADES mark/course selection export format. Upload multiple Programme Term files simultaneously or incrementally; courses and marks are saved and aggregated against each student PRN and Seat Number.',
    sheets: [
      {
        name: 'Student_Course_Data',
        columns: [
          { header: 'Faculty', required: 'Recommended', format: 'Text', description: 'Faculty or College identifier / B_Faculty code.', width: 20 },
          { header: 'Program Term Name', required: 'Yes', format: 'Text', description: 'Full Programme Term Name (e.g. FYUGP Year I SEMESTER I). Multiple terms combine automatically per student.', width: 48 },
          { header: 'Bundle Number', required: 'Optional', format: 'Text (@)', description: 'Evaluation packet/bundle identifier.', width: 14, asText: true },
          { header: 'Course Code', required: 'Yes', format: 'Text Code (@)', description: 'Unique course code selected/attempted by the student.', width: 16, asText: true },
          { header: 'Course Name', required: 'Recommended', format: 'Text', description: 'Title of the selected course.', width: 32 },
          { header: 'Section', required: 'Optional', format: 'Text', description: 'Section code if applicable.', width: 10 },
          { header: 'Seat Number', required: 'Yes', format: 'Text (@)', description: 'Student exam Seat Number / Register Number.', width: 16, asText: true },
          { header: 'Marks', required: 'Optional', format: 'Number / Text', description: 'Awarded mark or AB/status value.', width: 10 },
          { header: 'Remark', required: 'Optional', format: 'Text', description: 'Evaluation remark (Pass, Absent, etc.).', width: 14 },
          { header: 'PRN', required: 'Yes', format: 'Text (@)', description: '12–16 digit Permanent Registration Number (keep as text).', width: 20, asText: true },
          { header: 'AM Max Marks', required: 'Optional', format: 'Number', description: 'Assessment Method maximum marks.', width: 14 },
          { header: 'AT Max Marks', required: 'Optional', format: 'Number', description: 'Assessment Type maximum marks.', width: 14 },
          { header: 'Teaching Learning Method', required: 'Optional', format: 'Text', description: 'e.g. Theory (TH) / Practical (PR).', width: 22 },
          { header: 'Assessment Type', required: 'Optional', format: 'Text', description: 'e.g. End Semester Exam (ESE) / Continuous Evaluation (CE).', width: 18 },
          { header: 'Assessment Method', required: 'Optional', format: 'Text', description: 'Written, Viva, Practical, Project, etc.', width: 18 },
          { header: 'User Name', required: 'Optional', format: 'Text', description: 'Evaluator / operator username.', width: 20 },
          { header: 'Imported on', required: 'Optional', format: 'Date/Time Text', description: 'Import date stamp from portal.', width: 18 },
          { header: 'User type ( examiner/moderator/evaluator)', required: 'Optional', format: 'Text', description: 'Role of uploaded mark entry: examiner, moderator, or evaluator.', width: 26 },
          { header: 'Import type ( modified / imported)', required: 'Optional', format: 'Text', description: 'Indicates imported vs modified upload type.', width: 24 },
          { header: 'ADEC Name', required: 'Optional', format: 'Text', description: 'Assessment / ADES center or camp name.', width: 22 }
        ],
        rows: [
          [
            '99COM0001',
            'Bachelor of Commerce(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I',
            'BND101',
            'KU1DSCCOM101',
            'Principles of Management',
            'A',
            '2500101',
            42,
            'Entered',
            '2025012600001001',
            50,
            50,
            'Theory',
            'ESE',
            'Written Exam',
            'eval_user_01',
            '2026-12-10 11:20',
            'evaluator',
            'imported',
            'ADEC_KANNUR_01'
          ],
          [
            '99COM0001',
            'Bachelor of Commerce(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER II',
            'BND204',
            'KU2DSCCOM102',
            'Financial Accounting Standards',
            'A',
            '2500101',
            46,
            'Verified',
            '2025012600001001',
            50,
            50,
            'Theory',
            'ESE',
            'Written Exam',
            'mod_user_02',
            '2026-12-15 15:05',
            'moderator',
            'modified',
            'ADEC_KANNUR_01'
          ],
          [
            '99ENG0001',
            'Bachelor of Arts in English(with Credits)-Regular-FYUGP-2025-English-BA Year I SEMESTER I',
            'BND118',
            'KU1DSCENG101',
            'Foundations of Literary Studies',
            'B',
            '2500102',
            38,
            'Entered',
            '2025012600001002',
            50,
            50,
            'Theory',
            'ESE',
            'Written Exam',
            'examiner_03',
            '2026-12-11 09:45',
            'examiner',
            'imported',
            'ADEC_THALASSERY'
          ]
        ]
      }
    ]
  }
};

const SIMPLE_LOOKUP_SAMPLE_SHEETS = [
  {
    name: 'Categories',
    nameHeader: 'categoryName',
    idHeader: 'categoryId',
    desc: 'Social / reservation category name and numeric Portal ID.',
    rows: [['General', '1'], ['Scheduled Castes', '2'], ['SEBC-Muslim', '10']]
  },
  {
    name: 'Castes',
    nameHeader: 'Caste',
    idHeader: 'CasteId',
    desc: 'Caste / community name and numeric CasteId.',
    rows: [['Nair', '101'], ['Thiyyas', '169'], ['Mappila', '168']]
  },
  {
    name: 'Religions',
    nameHeader: 'religion',
    idHeader: 'religionId',
    desc: 'Religion name and Portal religionId.',
    rows: [['Hindu', '1'], ['Islam', '2'], ['Christian', '3']]
  },
  {
    name: 'Countries',
    nameHeader: 'CountryName',
    idHeader: 'CountryId',
    desc: 'Country / nationality name and Portal CountryId.',
    rows: [['India', '107'], ['Nepal', '108'], ['United Arab Emirates', '224']]
  },
  {
    name: 'States',
    nameHeader: 'corrStateName',
    idHeader: 'corrStateId',
    desc: 'State name and Portal corrStateId.',
    rows: [['Kerala', '18'], ['Karnataka', '17'], ['Tamil Nadu', '31']]
  },
  {
    name: 'Qualifications',
    nameHeader: 'QualificationName',
    idHeader: 'QualificationFacultyId',
    desc: 'Qualifying +2 / Higher Secondary Board and Faculty ID.',
    rows: [['HSE - Kerala', '2'], ['CBSE', '2'], ['ISC', '2']]
  },
  {
    name: 'Streams',
    nameHeader: 'StreamName',
    idHeader: 'QualificationSpecializationId',
    desc: 'Academic stream (Science, Commerce, Humanities) and Specialization ID.',
    rows: [['Science', '1'], ['Commerce', '2'], ['Humanities', '3']]
  }
];

/**
 * Builds the comprehensive guided Master Lookup template spec (Programmes + Colleges + Email + User Details + 7 Simple Lookups).
 */
export function buildMasterLookupTemplateSpec(maxTerms = 10) {
  const extraTermCols = Array.from({ length: maxTerms - 1 }, (_, i) => ({
    header: `Programme Term ${i + 2}`,
    required: 'Optional',
    format: 'Text',
    description: `Additional Programme Term Name #${i + 2} (supports up to ${maxTerms} terms per programme).`,
    width: 64
  }));

  const combinedCols = [
    { header: 'Programme Name (Reference)', required: 'Yes', format: 'Text', description: 'Programme Name as it appears in the Kannur University Admission Portal.', width: 42 },
    { header: 'Admission Year', required: 'Yes', format: 'YYYY (e.g. 2024, 2025)', description: 'Admission cohort year; lets the same programme have separate definitions across 2024, 2025, etc.', width: 15, asText: true },
    { header: 'ProgramCode', required: 'Yes', format: 'Text Code', description: 'University ProgramCode (e.g. UCAKANGS25).', width: 16 },
    { header: 'workFlowId', required: 'Yes', format: 'Numeric ID', description: 'Portal workFlowId (e.g. 82, 151).', width: 12 },
    { header: 'Portal Program Name', required: 'Yes', format: 'Text', description: 'Our Portal Programme Name (before the Year/Semester suffix).', width: 58 },
    { header: 'Program Name', required: 'Yes', format: 'Text', description: 'Term 1 Programme Term Name (full Year + Semester string).', width: 64 },
    ...extraTermCols,
    { header: 'CollegeId', required: 'Yes', format: 'Numeric ID', description: 'Portal CollegeId (e.g. 435).', width: 12 },
    { header: 'CollegeCode', required: 'Yes', format: 'Numeric/Text Code', description: 'Official CollegeCode (e.g. 435).', width: 14 },
    { header: 'College Name', required: 'Yes', format: 'Text', description: 'Official College / University Department name.', width: 38 },
    { header: 'CLG Name', required: 'Recommended', format: 'Text', description: 'Full College Address / Campus description.', width: 60 }
  ];

  const padTerms = (t2 = '') => [t2, ...new Array(Math.max(0, maxTerms - 2)).fill('')];
  const combinedRows = [
    [
      'FYUGP BA Kannada', '2025', 'UCAKANGS25', '82',
      'Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada',
      'Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER I',
      ...padTerms('Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER II'),
      '435', '435', 'Department of Anthropology', 'Department of Anthropology,Dr. Janaki Ammal Campus,Palayad'
    ],
    [
      'FYUGP BA Functional English', '2024', 'UCAFENGS24', '78',
      'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English',
      'Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER I',
      ...padTerms('Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2024-Functional English-BA Year I SEMESTER II'),
      '432', '432', 'School of Behavioural Sciences, Mangattuparamba', 'Department of Behavioural Sciences,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567'
    ],
    [
      'Five Year Integrated Masters Programme in  Clinical Psychology', '2025', 'PFPSYGS25', '151',
      'Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology',
      'Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology-FYIMP Year I SEMESTER I',
      ...padTerms('Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology-FYIMP Year I SEMESTER II'),
      '127', '127', 'Department of Music', 'Department of Music'
    ]
  ];

  const simpleSheets = SIMPLE_LOOKUP_SAMPLE_SHEETS.map(s => ({
    name: s.name,
    columns: [
      { header: s.nameHeader, required: 'Yes', format: 'Text', description: s.desc, width: 28 },
      { header: s.idHeader, required: 'Yes', format: 'Numeric ID', description: `Mapped Portal ID for ${s.name}.`, width: 24, asText: true }
    ],
    rows: s.rows
  }));

  return {
    filename: 'Programme_and_College_Master_Template.xlsx',
    title: 'Kannur University Master Lookup Directories — Complete Guided Template',
    overview: 'Each tab corresponds to a Master Directory. Edit any tab with 3 sample rows and upload it directly without removing Instructions_Guide.',
    sheets: [
      { name: 'Programme_and_College_Master', columns: combinedCols, rows: combinedRows },
      ...EXCEL_IMPORT_TEMPLATES.venueEmailDirectory.sheets,
      ...EXCEL_IMPORT_TEMPLATES.userDetails.sheets,
      ...simpleSheets
    ]
  };
}

/**
 * Builds a single-tab guided template for MasterLookupDefinitionPage tabs.
 */
export function buildLookupTabTemplateSpec(tabKey, maxTerms = 10) {
  if (tabKey === 'email_directory') return EXCEL_IMPORT_TEMPLATES.venueEmailDirectory;
  if (tabKey === 'user_details') return EXCEL_IMPORT_TEMPLATES.userDetails;
  const simpleMatch = SIMPLE_LOOKUP_SAMPLE_SHEETS.find(s => s.name.toLowerCase().startsWith(tabKey.slice(0, 4)));
  if (simpleMatch) {
    return {
      filename: `${simpleMatch.name}_Lookup_Template.xlsx`,
      title: `${simpleMatch.name} Master Lookup — Import Template`,
      overview: `Add ${simpleMatch.name} names and Portal IDs in Sheet 1, keeping exact column headers.`,
      sheets: [{
        name: simpleMatch.name,
        columns: [
          { header: simpleMatch.nameHeader, required: 'Yes', format: 'Text', description: simpleMatch.desc, width: 30 },
          { header: simpleMatch.idHeader, required: 'Yes', format: 'Numeric ID', description: `Mapped Portal ID (${simpleMatch.idHeader}).`, width: 24, asText: true }
        ],
        rows: simpleMatch.rows
      }]
    };
  }
  return buildMasterLookupTemplateSpec(maxTerms);
}

/**
 * Builds a guided Course Moderation template pre-filled with loaded courses (or 3 sample courses if empty).
 */
export function buildAdesModerationTemplateSpec(distinctCourses = [], courseModerationMap = {}) {
  const base = EXCEL_IMPORT_TEMPLATES.adesModeration;
  if (!Array.isArray(distinctCourses) || distinctCourses.length === 0) {
    return base;
  }
  return {
    ...base,
    sheets: [{
      ...base.sheets[0],
      rows: distinctCourses.map(c => [c.courseCode, courseModerationMap[c.normCode] || 0])
    }]
  };
}


