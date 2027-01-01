export const TOOL_GUIDES = {
  'studio': {
    title: 'Report Template Studio - Excel & PDF Report Maker Guide',
    icon: 'LayoutTemplate',
    description: 'Turn any uploaded Excel, CSV, TSV, or ZIP spreadsheet into polished, print-ready PDF and styled Excel (.xlsx) reports with reusable templates.',
    sections: [
      {
        heading: '1. Multi-Sheet Data, Cleaning & Pivot Engine',
        content: 'Upload .xlsx, .xls, .csv, .tsv, or .zip files, pick any sheet (or combine all sheets), override the detected header row, filter with AND/OR rules, sort by multiple columns, deduplicate, and optionally aggregate into a Pivot Summary.'
      },
      {
        heading: '2. Computed Columns, Formats & Conditional Highlights',
        content: 'Add Excel fields, serial numbers, combined columns, math/percentage formulas, date parts, static labels, or signature boxes. Format numbers, INR/USD currency, percentages, dates, and preserve 12+ digit IDs/PRNs as exact text. Highlight matching cells automatically.'
      },
      {
        heading: '3. Styled PDF, OOXML Excel & Reusable Templates',
        content: 'Export auto-fitted multi-page PDFs with repeating headers, KPI cards, group banners, Page X of Y footers, and signature lines — or styled .xlsx workbooks with merged headers, freeze panes, auto-filters, native SUM/AVERAGE formulas, print titles, and batch ZIP archives. Save, undo/redo, or share templates as JSON.'
      }
    ]
  },
  'revaluation': {
    title: 'Revaluation Process - Odd & Even Semester Guide',
    icon: 'TableProperties',
    description: 'Merge multiple Revaluation Application reports with the Result Excel Sheet (Odd Semesters 1, 3, 5) or Centralized Camp Report (Even Semesters 2, 4, 6).',
    sections: [
      {
        heading: '1. Odd Semester Valuation (Sem 1, 3, 5)',
        content: 'Stack multiple Revaluation Application Reports and compare directly against the single Result Excel Sheet (filtered for TH + ESE assessment entries) on PRN + Course Code.'
      },
      {
        heading: '2. Even Semester Camp Valuation (Sem 2, 4, 6)',
        content: 'Drag & drop or upload Camp Report(s) (strictly filtered to Exact Match rows when Match_Status is present) and optionally upload ADES Report(s) to extract Seat Numbers against PRN into a "Register number" column right after PRN Number.'
      },
      {
        heading: '3. Paid Filter, Exports & Template Studio',
        content: 'Automatically filters for Paid applications, summarizes matched vs unmatched entries, exports clean CSV/Excel sheets preserving 16-digit PRNs, and sends merged tables directly to Template Creator.'
      }
    ]
  },
  'splitter': {
    title: 'Excel Lot Splitter - Extraction Logic & Guide',
    icon: 'FileDown',
    description: 'Split a large Excel worksheet into smaller lots/chunks and download them bundled in a ZIP archive.',
    sections: [
      {
        heading: '1. Splitting Modes',
        content: 'Choose between "Fixed Row Count" (e.g. 500 rows per file) or "Group by Column" (e.g. Center Code, College, or Program).'
      },
      {
        heading: '2. Header & Style Preservation',
        content: 'Preserves the original source header row in every split file with auto-fitted column widths.'
      },
      {
        heading: '3. ZIP Archiving',
        content: 'All split chunks are generated in-memory and bundled into a single ZIP archive for fast download.'
      }
    ]
  },
  'merger': {
    title: 'Excel Sheet Merger - Extraction Logic & Guide',
    icon: 'FileStack',
    description: 'Combine multiple Excel sheets into a single document with sequence-agnostic header alignment and strict text preservation for 15+ digit transaction reference numbers.',
    sections: [
      {
        heading: '1. Multi-File Ingestion',
        content: 'Upload any number of Excel workbooks or CSV files simultaneously, or upload a ZIP containing all target files.'
      },
      {
        heading: '2. Sequence-Agnostic Header Alignment',
        content: 'Performs sequence-agnostic column union across all worksheets so columns align under matching headers regardless of order.'
      },
      {
        heading: '3. 15–18 Digit Text & Reference Protection',
        content: 'Headers like CLIENTAPPTRANSCATIONREFERENCENUMBER, TRANSCATIONREFERENCENUMBER, DESCRIPTION, OTHERPARAMETERS, REF1 and 12+ digit numbers are explicitly preserved as text (@) to prevent scientific notation and precision loss.'
      },
      {
        heading: '4. Export',
        content: 'Outputs a consolidated single-sheet master XLSX with autofilter and auto-fitted column widths.'
      }
    ]
  },
  'sll-nominal': {
    title: 'Venue-Wise Nominal Roll - Extraction Logic & Guide',
    icon: 'FileText',
    description: 'Generate venue-wise nominal roll sheets and PDFs with merged student registration cells.',
    sections: [
      {
        heading: '1. Input Requirements',
        content: 'Student registration roster with Center, Venue/Hall, Register No, Student Name, Subject Codes.'
      },
      {
        heading: '2. Venue Grouping & Cell Merging',
        content: 'Groups students by Center and Hall. Multi-subject registrations for the same student are merged across adjacent rows.'
      },
      {
        heading: '3. Attendance & Signature Grids',
        content: 'Generates invigilator attendance sheets with signature boxes and barcode header strips.'
      }
    ]
  },
  'qp-statement': {
    title: 'QP Statement Report - Extraction Logic & Guide',
    icon: 'CalendarRange',
    description: 'Compile daily printing lists and venue packing slips for examination question papers.',
    sections: [
      {
        heading: '1. Date & Session Isolation',
        content: 'Filters registrations by Exam Date and Session (Morning / Afternoon).'
      },
      {
        heading: '2. QP Code & Packet Count Aggregation',
        content: 'Calculates total candidate counts per Question Paper code across all participating examination centers.'
      },
      {
        heading: '3. Packing Slips',
        content: 'Generates venue-wise packet packing slips and master printing manifests.'
      }
    ]
  },
  'qp-label': {
    title: 'QP Label Generator - Extraction Logic & Guide',
    icon: 'TableProperties',
    description: 'Generate packet covers and Question Paper envelope labels sorted by center and subject.',
    sections: [
      {
        heading: '1. Input Data',
        content: 'Center allotments, QP Codes, Subject Names, Date, Session, and Packet Sizes.'
      },
      {
        heading: '2. Label Layout Calculation',
        content: 'Computes standard envelope stickers (e.g. 2x4 or 3x8 per A4 sheet) with center codes, subject title, QP code, and student count.'
      },
      {
        heading: '3. Print Output',
        content: 'Direct-to-print formatted sticker grids.'
      }
    ]
  },
  'course-wise-venue-date': {
    title: 'Course Wise Venue Wise Datewise Report - Logic & Guide',
    icon: 'CalendarDays',
    description: 'Merge student pre-exam registration rosters with timetables into structured course allocations with candidate counts and verification keys.',
    sections: [
      {
        heading: '1. Dual Source Ingestion',
        content: 'Upload Source 1 (Pre-Exam candidate registration spreadsheet) and Source 2 (Examination Timetable schedule).'
      },
      {
        heading: '2. Candidate Count Aggregation',
        content: 'Groups student registrations by Programme Name, Course Code, and Venue Code, summing the registered student count.'
      },
      {
        heading: '3. Timetable Date & Timing Enrichment',
        content: 'Matches Course Code against Timetable to populate Exam Date (DD/MM/YYYY), Course Start Time, and Course End Time.'
      },
      {
        heading: '4. Group Hierarchy & Verification Keys',
        content: 'Copies ImmediateParentGroupName to ParentGroupName when blank, and generates Concatenate_Groupname_Course Code and PGM_Date_CourseCode_Venue composite keys.'
      }
    ]
  },
  'compare': {
    title: 'Data Comparison & Reconciliation - Logic & Guide',
    icon: 'GitCompare',
    description: 'Fuzzy match & compare Excel datasets, identify partial matches, detect discrepancies, and export audit reports.',
    sections: [
      {
        heading: '1. Primary & Secondary Datasets',
        content: 'Upload Dataset A (e.g. Portal Master) and Dataset B (e.g. College Roster).'
      },
      {
        heading: '2. Matching Algorithms',
        content: 'Supports exact key matching, normalized key matching, and fuzzy Levenshtein string distance comparisons.'
      },
      {
        heading: '3. Audit Categorization',
        content: 'Classifies records into Exact Matches, Discrepant Fields, Present only in A, and Present only in B.'
      }
    ]
  },
  'shortener': {
    title: 'URL Shortener & QR Studio - Logic & Guide',
    icon: 'Link',
    description: 'Create short links, custom aliases, high-res QR codes, and batch-shorten entire Excel roster columns.',
    sections: [
      {
        heading: '1. Link Shortening & Aliases',
        content: 'Makes a short link with a random code or your own alias. OpsGrid links open for everyone once the short link function is in the database; until then they open only for you, and TinyURL is the choice for links you share.'
      },
      {
        heading: '2. Batch Excel Processing',
        content: 'Upload an Excel sheet with a column of long URLs; adds the short links to the sheet and gives the QR codes as a ZIP of pictures.'
      },
      {
        heading: '3. QR Codes',
        content: 'QR codes are drawn in your browser as PNG pictures large enough to print.'
      }
    ]
  },
  'image-tools': {
    title: 'Image Tools & Signature Studio - Logic & Guide',
    icon: 'Sparkles',
    description: 'Photos and signatures at the exact size a form asks for, signatures drawn or lifted from paper, print sheets, and everyday picture editing.',
    sections: [
      {
        heading: '1. Photo or signature for a form',
        content: 'Choose a size, or type the pixels and KB from the notice and keep it in your own list. The face is found and placed for you; drag to change it. With several pictures open, "Do this to all" makes every one and lists those that need a look, such as a photo with no face or with two.'
      },
      {
        heading: '2. Signatures',
        content: 'Draw with a mouse, finger or pen, type a name, or photograph a signature on paper. Shadows, lines and dust are removed and only the ink is kept. It can be saved with no background, fitted to a form size, or placed on another picture.'
      },
      {
        heading: '3. Hiding private details',
        content: 'Use the black box for register numbers, marks and signatures. Blur and pixels look softer but short numbers can sometimes be guessed back. The face finder can miss a face, so check the picture before sharing it.'
      },
      {
        heading: '4. Your pictures stay on this computer',
        content: 'Everything runs in the browser, including the face finder and the background remover. No picture is uploaded. Camera details and location are left out of every file you save.'
      }
    ]
  },
  'pdf-tools': {
    title: 'PDF Tool Studio - Logic & Guide',
    icon: 'FileText',
    description: '36 PDF tools: arrange, merge and split pages, write, sign and fill forms, clean and read scans, black out, lock and shrink, and convert to and from Word, Excel, PowerPoint and pictures.',
    sections: [
      {
        heading: '1. Your files stay on this computer',
        content: 'Every tool runs in the browser. No PDF is sent to a server, and scanned text in English and Malayalam is read here too.'
      },
      {
        heading: '2. Working on a file',
        content: 'Add your files once and use one tool after another. Most tools show the finished page before you download. Keep working on it applies the change and leaves the file open for the next tool, and Undo takes it back. Split can start a new file wherever words such as Register No appear. Fill a form can make one form for each row of an Excel file. Several steps in one go runs a saved list of steps on many files; passwords are never saved with the list.'
      },
      {
        heading: '3. What to check afterwards',
        content: 'Text read from a scan can have mistakes, so compare names, numbers and marks with the original. Converted Word and PowerPoint files keep text, tables and pictures, but the layout can differ a little, and charts are left out.'
      },
      {
        heading: '4. Black out and lock',
        content: 'Black out details turns the page into a picture, so the hidden words are really gone. Crop margins only hides the trimmed part. Lock with a password encrypts the file with your password; nobody can open it if the password is lost. Sign PDF places a picture of a signature, which is not a digital certificate.'
      }
    ]
  },
  'admission-import': {
    title: 'Admission Import - Extraction Logic & Guide',
    icon: 'Database',
    description: 'Automate ingestion, sequence-agnostic schema normalization, lookup enrichment, and export to 40-column master XLSX.',
    sections: [
      {
        heading: '1. Sequence-Agnostic Column Mapping',
        content: 'Automatically resolves column aliases (e.g. StudentName, FullName, Name -> StudentName) regardless of column order.'
      },
      {
        heading: '2. Code & Category Lookup Enrichment',
        content: 'Cross-references Category, Caste, Religion, College, and Degree against standardized university lookup dictionaries.'
      },
      {
        heading: '3. Standard 40-Column Master XLSX',
        content: 'Generates compliant 40-column import files with autofilter and data type validations.'
      }
    ]
  },
  'course-master-import': {
    title: 'Course Master Import - Extraction Logic & Guide',
    icon: 'BookOpen',
    description: 'Process course syllabus matrices into 37 standardized master columns with optional DSC 1 / 2 duplication and multi-subject exports.',
    sections: [
      {
        heading: '1. 37-Column Course Master & 10-Column Group Master',
        content: 'Parses course syllabus sheets, building the complete Group Hierarchy and 37 standardized Course Master columns.'
      },
      {
        heading: '2. Marks & Evaluation Calculations',
        content: 'AMMaxMarks = (TH Max + PR Max), AMMinMarks = (TH Min + PR Min) for ESE and CE components. ATMinMarks is fixed to 0.'
      },
      {
        heading: '3. Sorting & Multi-Column Filtering',
        content: 'Interactive Ascending/Descending sorting on all 37 headers and column-specific instant search.'
      }
    ]
  },
  'affiliated-programs': {
    title: 'Affiliated Programme Details - Extraction Logic & Guide',
    icon: 'Building2',
    description: 'Split and explode comma-separated course details, extract course codes, names, programme year, and semester term with dual reporting formats.',
    sections: [
      {
        heading: '1. Format 1: Deduplicated Report (7 Columns)',
        content: 'College Code, College Name, Programme Year, Program Term Name, Course Details, Course Code, Course Name. Filters duplicate courses for a programme for a specific college, year, and term.'
      },
      {
        heading: '2. Format 2: All Rows Exploded Report (9 Columns)',
        content: 'College Code, College Name, Program Code, Program Term, Programme Year, Program Term Name, Course Details, Course Code, Course Name. Retains all exploded rows without deduplication.'
      },
      {
        heading: '3. Regex Transformations',
        content: 'Exploder: r\',\\s*(?=\\()\' | Year: r\'(Year\\s+[IVXLCDM]+)\' | Term: r\'(SEMESTER\\s+[IVXLCDM]+)\' | Code: r\'^\\(([^)]+)\\)\''
      },
      {
        heading: '4. Export Options',
        content: 'Export either format independently or export a combined 2-Sheet Excel workbook containing both Unique_Deduplicated_Courses and All_Exploded_Rows sheets.'
      }
    ]
  },
  'ades-supplementary-calculator': {
    title: 'ADES Supplementary & Improvement Calculator Guide',
    description: 'Specialized examination result calculator for combined Supplementary and Improvement sessions with multi-event baseline carry-forward.',
    sections: [
      {
        heading: '1. Dual-Report Architecture',
        content: 'Upload the current session ADES marks Excel along with one or more previous event ADES reports (earlier regular or supplementary sessions).'
      },
      {
        heading: '2. Improvement Repetition & Carry-Forward Rule',
        content: 'For Improvement candidates, only the ESE-TH component is repeated. All other components (CE-TH, CE-PR, and ESE-PR) are strictly carried forward from the student’s previous event record.'
      },
      {
        heading: '3. Supplementary Repetition & Carry-Forward Rule',
        content: 'For Supplementary candidates, ESE-TH and ESE-PR are repeated. Continuous evaluation marks (CE-TH, CE-PR) are strictly carried forward from the earlier event record.'
      },
      {
        heading: '4. Multi-Event Historical Baseline Index',
        content: 'Supports multiple earlier regular or supplementary event files indexed by PRN + Course Code to automatically resolve prior marks.'
      },
      {
        heading: '5. Configurable Improvement Scoring Policy',
        content: 'Choose between "Current Attempt Marks" (default) or "Best of Both" (higher of current and previous ESE-TH marks).'
      }
    ]
  },
  'ades-result-calculator': {
    title: 'ADES Result Calculator - Calculation & Moderation Guide',
    icon: 'Calculator',
    description: 'Calculates ESE (30% ceiling rule), Continuous Evaluation (CE), and aggregate course marks (35% overall rule) with course-level Moderation Engine across 31 standardized columns.',
    sections: [
      {
        heading: '1. Student-Course Level Grouping',
        content: 'Groups raw assessment rows by (Faculty, Program Term Name, Seat Number, PRN, Course Code, Course Name) to aggregate individual component marks.'
      },
      {
        heading: '2. ESE Component & 30% Pass Rule',
        content: 'Sums Practical (PR) and Theory (TH) ESE marks. ESE - Max = (ESE - PR Max + ESE - TH Max). ESE - Min = ceil(0.30 × ESE - Max). ESE Overall = (ESE - PR Obtained + ESE - TH Obtained). ESE Pass = "Pass" if ESE Overall >= ESE - Min else "Fail".'
      },
      {
        heading: '3. Continuous Evaluation (CE) Component',
        content: 'Sums Practical (PR) and Theory (TH) CE marks. CE - Max = (CE - PR Max + CE - TH Max). CE - Min = 0. CE Overall Marks = (CE - PR Obtained + CE - TH Obtained).'
      },
      {
        heading: '4. Aggregate Course & 35% Overall Pass Rule',
        content: 'Overall Maximum = ESE - Max + CE - Max. Overall Minimum = ceil(0.35 × Overall Maximum). Course Overall Marks = ESE Overall + CE Overall Marks. Overall pass = "Pass" if Course Overall Marks >= Overall Minimum else "Fail".'
      },
      {
        heading: '5. Combined Course Pass/Fail Status',
        content: 'Course Pass/Fail status is "Pass" only if BOTH ESE Pass is "Pass" AND Overall pass is "Pass". If either condition fails, final status is "Fail".'
      },
      {
        heading: '6. Course Moderation Engine (Theory Only vs PR-Only Option)',
        content: 'Set course-specific moderation limits M_limit via interactive matrix or by uploading a Moderation Excel. Moderation is effected only on courses with an ESE Theory (TH) component by default. Courses with solely ESE - PR are excluded unless the user enables the "Allow Moderation on Solely ESE - PR Courses" toggle in the Moderation tab. Formula: Marks Needed = max(ESE Deficit, Overall Deficit). If Marks Needed <= M_limit, student is awarded Moderation Marks = Marks Needed, turning ESE Pass, Overall pass, and Course Pass/Fail to "Pass".'
      },
      {
        heading: '7. Master 31-Column Export',
        content: 'Exports complete formatted 31-column calculation sheets to Excel with sheet name "Output file ", including the Moderation Marks column directly next to Course Pass/Fail.'
      },
      {
        heading: '8. Course-Wise Pass Simulation (+0 to +10 Moderation)',
        content: 'Provides an instant simulation matrix and Excel export for each course showing total student appearances, Normal Pass count (0 Moderation), and simulated pass counts if +1, +2, +3, ..., +10 moderation marks are awarded.'
      }
    ]
  },
  'ades-pass-simulation': {
    title: 'ADES Pass Simulation (+0 to +10) - Guide',
    icon: 'TrendingUp',
    description: 'Standalone course-wise what-if pass simulation engine (+0 to +10 moderation marks) enforcing both the 30% ESE ceiling and 35% aggregate pass rules.',
    sections: [
      {
        heading: '1. Supported Input Files',
        content: 'Accepts raw student-component Excel/CSV/ZIP dumps (AM/AT assessment marks) or already-calculated 31-column ADES Result Calculator workbooks.'
      },
      {
        heading: '2. Dual Pass Condition Enforcement',
        content: 'At every moderation level m from +0 to +10, a student passes a course only if BOTH rules pass: ESE Overall + m >= ceil(0.30 × ESE Max) AND Course Overall + m >= ceil(0.35 × Overall Max).'
      },
      {
        heading: '3. Absentees, Malpractice & Held Exclusions',
        content: 'Absent (Ab), Malpractice (MP), and Held (missing component) entries are automatically excluded from pass counts at all moderation levels.'
      },
      {
        heading: '4. Course-Wise & Student-Wise Tabs + Excel Exports',
        content: 'Switch between the Course-Wise Simulation tab (course_wise_pass_simulation.xlsx) and Student-Wise Simulation tab (Student × Course Matrix, Student Summary, +A vs +B side-by-side comparison, and student_wise_pass_simulation.xlsx). Practical-only moderation policy applies across both views.'
      }
    ]
  },
  'scheduler': {
    title: 'Timetable Scheduler - Logic & Guide',
    icon: 'CalendarDays',
    description: 'A dedicated tool to isolate structural blocks, map execution dates, and generate sorted venue logs.',
    sections: [
      {
        heading: '1. Block Matrix Scheduling',
        content: 'Isolates structural exam blocks and maps dates to morning and afternoon sessions.'
      },
      {
        heading: '2. Conflict & Clash Detection',
        content: 'Highlights overlapping exam subjects and student registration conflicts automatically.'
      },
      {
        heading: '3. Venue Logs Export',
        content: 'Generates chronological master timetable matrices and center-wise distribution spreadsheets.'
      }
    ]
  },
  'payment-reconciler': {
    title: 'Payment Reconciliation Engine - Logic & Guide',
    icon: 'CreditCard',
    description: 'Cross-reference university payment records (UPS) against payment gateways (ATOM / SBI ePay) to identify dropped callbacks and update failed transactions.',
    sections: [
      {
        heading: '1. Supported Data Sources & Auto-Detection',
        content: 'Accepts University Payment System (UPS) status exports alongside MIS/settlement reports from either ATOM Technologies or SBI ePay. The engine automatically inspects sheet headers to detect whether the uploaded gateway report is ATOM or SBI ePay.'
      },
      {
        heading: '2. Transaction Key Matching Logic',
        content: 'Cross-references the unique merchant transaction reference number: UPS "CLIENTAPPTRANSCATIONREFERENCENUMBER" is mapped directly against ATOM "Merchant Txn ID" or SBI ePay "MERCHANT ORDER NO". Supports secondary fallback to Bank/Gateway reference IDs.'
      },
      {
        heading: '3. Status Categorization & Action Needed',
        content: 'Categorizes each transaction into: 1) Action Needed (Money debited / Gateway SUCCESS, but UPS shows Failed/Initiated due to network drop); 2) Reconciled (Both Success, where UPS is "reconciled" or "Completed" and Gateway is "SUCCESS"); 3) Both Failed; 4) Discrepancy (UPS Success but Gateway Failed); 5) Missing in Gateway or UPS.'
      },
      {
        heading: '4. UPS Sync Export & Administrative Actions',
        content: 'Generates a ready-to-import "UPS Sync Update" Excel list with Student PRN, Transaction ID, Gateway Ref, and Amount to update the university portal. Provides 1-click clipboard copy of PRNs for batch verification and SQL IN (...) statements for database queries.'
      }
    ]
  },
  'admission-row-wise': {
    title: 'Admission Report Maker (Row Wise) - Logic & Guide',
    icon: 'Database',
    description: 'Unpivot wide admission registers with repeated course attributes (CourseCode1..N, CourseName1..N, ParentGroupName1..N) into normalized student records and extract Unique Program/Institute Course Masters.',
    sections: [
      {
        heading: '1. Unpivoting Repeated Course Columns',
        content: 'Scans all column headers to detect numeric suffixes (CourseCode1, CourseCode2, ..., CourseCode10). For each student, only slots with non-empty course code or name are extracted into clean, normalized row-by-row records.'
      },
      {
        heading: '2. ParentGroupName Fallback Rule',
        content: 'If ImmediateParentGroupName is present but ParentGroupName is blank for a course, the engine automatically copies ImmediateParentGroupName into ParentGroupName to ensure consistent classification.'
      },
      {
        heading: '3. Unique Program Course Master Report',
        content: 'Generates an exportable curriculum report containing deduplicated records across 7 core columns: Program, Part, Term, ParentGroupName, ImmediateParentGroupName, CourseCode, and CourseName.'
      },
      {
        heading: '4. Unique Institute Course Master Report',
        content: 'Generates an institution-level curriculum offering report with unique combinations across 6 key columns: Institute Code, Institute Name, ParentGroupName, ImmediateParentGroupName, CourseCode, and CourseName. Automatically matches college code and name columns.'
      },
      {
        heading: '5. Unique Course Master Report (4 Columns)',
        content: 'Generates an unduplicated curriculum catalog report across exactly 4 columns: ParentGroupName, ImmediateParentGroupName, CourseCode, and CourseName. Deduplicates across all institutions and programs, applying the ImmediateParentGroupName fallback when ParentGroupName is blank.'
      },
      {
        heading: '6. Unique Course Master Report (3 Columns)',
        content: 'Generates a streamlined curriculum catalog report across exactly 3 columns: ParentGroupName, CourseCode, and CourseName. For cases where only parent group and course identifiers are required, applying the ImmediateParentGroupName fallback when ParentGroupName is blank.'
      }
    ]
  },
  'dump-extractor': {
    title: 'Database Dump & Backup to Excel Extractor - Logic & Guide',
    icon: 'Database',
    description: 'Convert SQL dumps and PostgreSQL backups (.sql, .dump, and .gz or .zip copies) into structured Excel (.xlsx) workbooks while preserving data integrity and formatting.',
    sections: [
      {
        heading: '1. PostgreSQL COPY & SQL INSERT Extraction',
        content: 'Parses table schema and streaming tab-delimited records from PostgreSQL COPY ... FROM stdin blocks and standard SQL INSERT INTO statements across single or multiple tables.'
      },
      {
        heading: '2. Preserving Leading Zeros and Large Numeric IDs',
        content: 'Ensures PIN codes (e.g. 067001), phone numbers, Aadhar numbers (100000000001), and registration codes are preserved as text without losing leading zeros or turning into scientific notation (3.09E+11).'
      },
      {
        heading: '3. NULL and Escape Handling',
        content: 'Converts database null tokens (\\N, NULL) into clean empty cells rather than literal strings, and properly unescapes multiline addresses, tabs, and special characters.'
      },
      {
        heading: '4. High-Volume Python CLI Script',
        content: 'For large dump files (100MB+), run the bundled Python CLI tool: python3 extract_dump_to_xlsx.py "dumpfile.dump".'
      }
    ]
  },
  'master-definitions': {
    title: 'Programme & College Master Definitions - Logic & Guide',
    icon: 'Database',
    description: 'Manage, map, import & export official Kannur University reference codes for Programmes, Colleges, Castes, Categories, and Allotment IDs.',
    sections: [
      {
        heading: '1. 4-Column Programme & College Architecture',
        content: 'Programmes are stored with 4 essential fields: Programme Name (Reference) ↔ ProgramCode ↔ workFlowId ↔ Full Program Name. Colleges are stored with CollegeId ↔ CollegeCode ↔ College Name ↔ CLG Name (Campus).'
      },
      {
        heading: '2. Side-by-Side Excel Ingestion',
        content: 'Supports single-sheet uploads with Programme columns on the left and College columns on the right (separated by an empty column). Both sets of master records are extracted and deduplicated simultaneously.'
      },
      {
        heading: '3. Shared Persistent University Cache',
        content: 'All updates are saved to localStorage and synchronized instantly across Admission Import and Admission Row-Wise tools so your enrichment mappings are always up to date.'
      },
      {
        heading: '4. Excel Export & Reset Options',
        content: 'Download the complete master directory into a clean multi-sheet Defined_Admission_Master_Lookups.xlsx at any time, or reset back to official university defaults with a single click.'
      }
    ]
  },
  'venue-date-course-email': {
    title: 'Confisection Exam & Venue College Dispatch Report - Logic & Guide',
    icon: 'ShieldCheck',
    description: 'Unified confidential examination studio: cross-programme student aggregates, question paper packet calculations (20s/10s/5s), daily press print orders, venue packing slips, and automated college email circular dispatch.',
    sections: [
      {
        heading: '1. Universal Schedule Ingestion',
        content: 'Accepts standard 13-column confidential section schedules (Event Name, Center Code, Center Name, Venue Code, Venue Name, Program Name, Exam Date, Course Start Time, Course End Time, Course Code, Course Name, Student Count, venueId) as well as examination schedules containing College Email.'
      },
      {
        heading: '2. Cross-Programme Candidate Aggregation',
        content: 'When multiple academic programmes (e.g. BA, BCom, BSc) take the same course code at the same venue on the same date and session, student counts are automatically summed into a single Question Paper dispatch record.'
      },
      {
        heading: '3. Official College Email Directory & Circulars',
        content: 'Automatically maps college venue codes to verified university email addresses. Provides one-click "Copy All College Emails" (semicolon-separated for Gmail/Outlook BCC), single-click "Mail" links, and formal notification letters for Principals and Chief Superintendents.'
      },
      {
        heading: '4. Question Paper Packet Calculations',
        content: 'Automatically calculates sealed confidential bundles: Packets of 20, Packets of 10, Packets of 5, and Loose singles, with configurable buffer reserves (+1 per venue, +2 per venue, or +5%).'
      },
      {
        heading: '5. Comprehensive 5-Sheet Excel Export',
        content: 'Exports: (1) Confi_Master_Schedule (with College Emails), (2) Venue_Email_Dispatch, (3) Daily_Press_Print_Order, (4) Venue_Packing_Slips, and (5) Course_Master_Summary.'
      }
    ]
  },
  'confisection-exam-report': {
    title: 'Confisection Exam & Venue College Dispatch Report - Logic & Guide',
    icon: 'ShieldCheck',
    description: 'Unified confidential examination studio: cross-programme student aggregates, question paper packet calculations (20s/10s/5s), daily press print orders, venue packing slips, and automated college email circular dispatch.',
    sections: [
      {
        heading: '1. Universal Schedule Ingestion',
        content: 'Accepts standard 13-column confidential section schedules (Event Name, Center Code, Center Name, Venue Code, Venue Name, Program Name, Exam Date, Course Start Time, Course End Time, Course Code, Course Name, Student Count, venueId) as well as examination schedules containing College Email.'
      },
      {
        heading: '2. Cross-Programme Candidate Aggregation',
        content: 'When multiple academic programmes (e.g. BA, BCom, BSc) take the same course code at the same venue on the same date and session, student counts are automatically summed into a single Question Paper dispatch record.'
      },
      {
        heading: '3. Official College Email Directory & Circulars',
        content: 'Automatically maps college venue codes to verified university email addresses. Provides one-click "Copy All College Emails" (semicolon-separated for Gmail/Outlook BCC), single-click "Mail" links, and formal notification letters for Principals and Chief Superintendents.'
      },
      {
        heading: '4. Question Paper Packet Calculations',
        content: 'Automatically calculates sealed confidential bundles: Packets of 20, Packets of 10, Packets of 5, and Loose singles, with configurable buffer reserves (+1 per venue, +2 per venue, or +5%).'
      },
      {
        heading: '5. Comprehensive 5-Sheet Excel Export',
        content: 'Exports: (1) Confi_Master_Schedule (with College Emails), (2) Venue_Email_Dispatch, (3) Daily_Press_Print_Order, (4) Venue_Packing_Slips, and (5) Course_Master_Summary.'
      }
    ]
  },
  'student-course-aggregator': {
    title: 'Student Course Selection & Mark Aggregator - Logic & Guide',
    icon: 'GraduationCap',
    description: 'Save and aggregate student course selections, marks, bundle numbers, and evaluation entries across multiple Programme Terms on a single page keyed by PRN & Seat Number.',
    sections: [
      {
        heading: '1. Exact 20-Column Source Support',
        content: 'Reads Faculty, Program Term Name, Bundle Number, Course Code, Course Name, Section, Seat Number, Marks, Remark, PRN, AM Max Marks, AT Max Marks, Teaching Learning Method, Assessment Type, Assessment Method, User Name, Imported on, User type (examiner/moderator/evaluator), Import type (modified/imported), and ADEC Name from Excel, CSV, or ZIP files.'
      },
      {
        heading: '2. Multi-Term Incremental Persistence & Deduplication',
        content: 'Upload Programme Term files all together or add new terms later. Records are deduplicated deterministically and saved securely against PRN and Seat Number in Supabase & AES-256-GCM session cache.'
      },
      {
        heading: '3. Single-Page Profile & 3-Sheet Excel Export',
        content: 'Inspect every student’s term-by-term selected courses and evaluation history in Cards or Summary Table views, open full per-student transcripts, and export Student_Courses_Summary, Term_Wise_Breakdown, and Full_Consolidated_Records workbooks.'
      }
    ]
  },
  'seat-number-generator': {
    title: 'Seat Number Generator - Logic & Guide',
    icon: 'Ticket',
    description: 'Create new seat numbers for every student from the merged student course workbook.',
    sections: [
      {
        heading: '1. Workbook',
        content: 'Add the merged workbook with one row per student and paper. A sheet called "Merged" is chosen by itself when there is one. Each PRN is counted once, using its first row. You can also add a ZIP: all the workbooks inside are read together as one exam, so the serials run across them.'
      },
      {
        heading: '2. Seat number format',
        content: 'College code + two-digit year + programme code + mode code + three-digit serial. For example, college ABC, year 26, programme BSW and mode R give ABC26BSWR001.'
      },
      {
        heading: '3. Order',
        content: 'The serial starts at 001 for each programme in each college. Students are ordered by AEC-2 paper code, then female, male and others, then name, then PRN. Students without an AEC-2 paper come last and are flagged.'
      },
      {
        heading: '4. Programme codes',
        content: 'The programme name in the workbook must be in the Programme codes list, including the syllabus year. The download stays locked until every programme has a code.'
      },
      {
        heading: '5. Excel download',
        content: 'Four sheets: Summary_By_Programme, Summary_College_Programme, All_Students_Seat_List and Missing_AEC2_Flagged. PRN is kept as text.'
      },
      {
        heading: '6. Term ID report',
        content: 'A separate Excel file with Programme Name, Term Id, PRN, Seat Number (the old one) and Manual Seat Number (the new one). Set the Term ID of each programme in the Programme codes and Term IDs tab. You can paste a whole list from Excel there.'
      },
      {
        heading: '7. Import clashes',
        content: 'If a new seat number is the old seat number of another PRN in the same file, that student is left out of the Term ID report and goes to a separate Seat_Number_Clashes file. It shows the PRN that has the number now and the import order: Step 2 rows are free once the Term ID report has been imported, Step 3 rows after Step 2, and so on. Only the old numbers in the uploaded file can be checked.'
      }
    ]
  }
};
