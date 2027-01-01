import {
  Archive, BookOpen, Camera, CheckSquare, Crop, EyeOff, FileCode, FileDown, FileEdit, FileSearch, FileSpreadsheet, FileText, GitCompare, Hash, Image as ImageIcon,
  Images, Layers, LayoutGrid, ListChecks, Lock, PanelTop, PenTool, Presentation, RotateCw, Ruler, ScanLine, Scissors, ShieldCheck, TextSearch, Trash2, Type, Unlock, Wrench
} from 'lucide-react';

const PDF = { accept: '.pdf,application/pdf', label: 'PDF files' };
const PICTURES = { accept: 'image/*', label: 'pictures' };

/**
 * view: 'page' shows one page, 'grid' all pages, 'board' the open files, 'html' the code drawn as a page.
 * one: works on the open file only. all: takes every file together. live: the page shows the result as settings change.
 * keep: the result is a PDF that can stay open for the next tool.
 */
export const TOOL_GROUPS = [
  {
    name: 'Pages',
    tools: [
      { id: 'organize', name: 'Organize pages', short: 'Organize', icon: LayoutGrid, action: 'organize', verb: 'Download PDF', view: 'grid', one: true, keep: true, hint: 'Move, turn, copy or remove pages, or bring in pages from another PDF.' },
      { id: 'merge', name: 'Merge PDFs', short: 'Merge', icon: Layers, action: 'merge', verb: 'Merge and download', view: 'board', all: true, least: 2, keep: true, hint: 'Join several PDFs into one. Drag the files into order.' },
      { id: 'split', name: 'Split PDF', short: 'Split', icon: Scissors, action: 'split', verb: 'Split and download', view: 'grid', hint: 'Cut a PDF into parts. Each colour becomes one file.' },
      { id: 'deletePages', name: 'Remove pages', short: 'Remove', icon: Trash2, action: 'deletePages', verb: 'Download PDF', view: 'grid', one: true, keep: true, hint: 'Click the pages you do not want.' },
      { id: 'rotate', name: 'Turn pages', short: 'Turn', icon: RotateCw, action: 'rotate', verb: 'Download PDF', view: 'page', live: true, keep: true, hint: 'Turn all pages, or only some.' },
      { id: 'crop', name: 'Crop margins', short: 'Crop', icon: Crop, action: 'crop', verb: 'Download PDF', view: 'page', one: true, keep: true, hint: 'Drag on the page to choose what stays.' },
      { id: 'pageSize', name: 'Change page size', short: 'Size', icon: Ruler, action: 'pageSize', verb: 'Download PDF', view: 'page', live: true, keep: true, hint: 'Make every page A4, A3, US Letter or Legal.' },
      { id: 'printLayout', name: 'Print several per sheet', short: 'Print', icon: BookOpen, action: 'printLayout', verb: 'Download PDF', view: 'page', live: true, keep: true, hint: 'Put 2, 4, 6 or 9 pages on each sheet, or make a booklet.' }
    ]
  },
  {
    name: 'Write and sign',
    tools: [
      { id: 'edit', name: 'Write and mark', short: 'Edit', icon: FileEdit, action: 'edit', verb: 'Download PDF', view: 'page', one: true, keep: true, hint: 'Add text, ticks, highlights, drawings and pictures, then drag them into place.' },
      { id: 'sign', name: 'Sign PDF', short: 'Sign', icon: PenTool, action: 'sign', verb: 'Download signed PDF', view: 'page', one: true, keep: true, hint: 'Draw, type or photograph a signature, or add a seal.' },
      { id: 'forms', name: 'Fill a form', short: 'Form', icon: CheckSquare, action: 'fillForm', verb: 'Download filled form', view: 'page', one: true, keep: true, hint: 'Type straight into the boxes, or fill one form for each row of an Excel file.' },
      { id: 'watermark', name: 'Watermark', short: 'Watermark', icon: Type, action: 'watermark', verb: 'Download PDF', view: 'page', live: true, keep: true, hint: 'Put words such as CONFIDENTIAL, or a logo, across the pages.' },
      { id: 'headerFooter', name: 'Header and footer', short: 'Header', icon: PanelTop, action: 'headerFooter', verb: 'Download PDF', view: 'page', live: true, keep: true, hint: 'Write a title, date, file name or page number at the top and bottom.' },
      { id: 'pageNumbers', name: 'Page numbers', short: 'Numbers', icon: Hash, action: 'pageNumbers', verb: 'Download PDF', view: 'page', live: true, keep: true, hint: 'Number the pages at the top or bottom.' }
    ]
  },
  {
    name: 'Scans and size',
    tools: [
      { id: 'scan', name: 'Scan to PDF', short: 'Scan', icon: Camera, action: 'imagesToPdf', verb: 'Download PDF', view: 'board', all: true, keep: true, input: { ...PICTURES, label: 'photos of pages' }, hint: 'Photograph pages with the camera, or add photos.' },
      { id: 'cleanScan', name: 'Clean up a scan', short: 'Clean', icon: ScanLine, action: 'cleanScan', verb: 'Download PDF', view: 'page', live: true, keep: true, hint: 'Straighten crooked pages and turn grey or shadowed paper white.' },
      { id: 'searchable', name: 'Make a scan searchable', short: 'Searchable', icon: FileSearch, action: 'makeSearchable', verb: 'Read and download', view: 'page', keep: true, hint: 'The pages look the same, but you can search and copy the words.' },
      { id: 'compress', name: 'Make smaller', short: 'Smaller', icon: FileDown, action: 'compress', verb: 'Make smaller and download', view: 'page', live: true, keep: true, hint: 'Shrink a PDF, or get it under a KB limit for a website.' },
      { id: 'repair', name: 'Repair PDF', short: 'Repair', icon: Wrench, action: 'repair', verb: 'Repair and download', view: 'page', keep: true, hint: 'Recover the pages of a damaged PDF.' }
    ]
  },
  {
    name: 'Protect and check',
    tools: [
      { id: 'redact', name: 'Black out details', short: 'Black out', icon: EyeOff, action: 'redact', verb: 'Black out and download', view: 'page', one: true, keep: true, hint: 'Hide names or numbers. What is under the black is removed from the file.' },
      { id: 'removeHidden', name: 'Remove hidden details', short: 'Hidden', icon: ShieldCheck, action: 'removeHidden', verb: 'Download clean copy', view: 'page', keep: true, hint: 'Take out the author, dates, comments, attachments and scripts before you share a file.' },
      { id: 'protect', name: 'Lock with a password', short: 'Lock', icon: Lock, action: 'protect', verb: 'Lock and download', view: 'page', hint: 'Nobody can open the file without the password.' },
      { id: 'unlock', name: 'Remove a password', short: 'Unlock', icon: Unlock, action: 'unlock', verb: 'Download without password', view: 'page', hint: 'Save a copy without the password. You need to know it.' },
      { id: 'compare', name: 'Compare two PDFs', short: 'Compare', icon: GitCompare, action: 'comparePdfs', verb: 'Compare', view: 'board', all: true, least: 2, most: 2, hint: 'See what changed between two PDFs, side by side.' }
    ]
  },
  {
    name: 'Turn a PDF into',
    tools: [
      { id: 'pdf2excel', name: 'PDF to Excel', short: 'To Excel', icon: FileSpreadsheet, action: 'pdfToExcel', verb: 'Download Excel file', view: 'page', hint: 'Copy tables and text into an Excel file.' },
      { id: 'pdf2word', name: 'PDF to Word', short: 'To Word', icon: FileText, action: 'pdfToWord', verb: 'Download Word file', view: 'page', hint: 'Copy text and tables into a Word file you can edit.' },
      { id: 'pdf2text', name: 'PDF to text', short: 'To text', icon: TextSearch, action: 'pdfToText', verb: 'Get the text', view: 'page', hint: 'Copy the text, also from scans in English or Malayalam.' },
      { id: 'pdf2jpg', name: 'PDF to JPG or PNG', short: 'To JPG', icon: ImageIcon, action: 'pdfToImages', verb: 'Download pictures', view: 'page', hint: 'Save whole pages as pictures.' },
      { id: 'pictures', name: 'Save the pictures inside', short: 'Pictures', icon: Images, action: 'extractPictures', verb: 'Download pictures', view: 'page', hint: 'Take out the photos and logos that are in a PDF.' },
      { id: 'pdf2pdfa', name: 'PDF to PDF/A', short: 'To PDF/A', icon: Archive, action: 'toPdfA', verb: 'Download PDF/A', view: 'page', keep: true, hint: 'Save in the PDF/A-2b format used for long-term records.' }
    ]
  },
  {
    name: 'Make a PDF from',
    tools: [
      { id: 'jpg2pdf', name: 'Pictures to PDF', short: 'Pictures', icon: ImageIcon, action: 'imagesToPdf', verb: 'Download PDF', view: 'board', all: true, keep: true, input: PICTURES, hint: 'Put JPG, PNG or WebP pictures into one PDF.' },
      { id: 'word2pdf', name: 'Word to PDF', short: 'Word', icon: FileText, action: 'wordToPdf', verb: 'Convert to PDF', view: 'board', keep: true, input: { accept: '.docx', label: 'Word files (.docx)' }, hint: 'Headings, tables, pictures and Malayalam text are kept.' },
      { id: 'excel2pdf', name: 'Excel to PDF', short: 'Excel', icon: FileSpreadsheet, action: 'excelToPdf', verb: 'Convert to PDF', view: 'board', keep: true, input: { accept: '.xlsx,.xls,.xlsm,.csv', label: 'Excel or CSV files' }, hint: 'Every sheet becomes a PDF table.' },
      { id: 'ppt2pdf', name: 'PowerPoint to PDF', short: 'Slides', icon: Presentation, action: 'pptToPdf', verb: 'Convert to PDF', view: 'board', keep: true, input: { accept: '.pptx', label: 'PowerPoint files (.pptx)' }, hint: 'Each slide becomes a page.' },
      { id: 'html2pdf', name: 'HTML to PDF', short: 'HTML', icon: FileCode, action: 'htmlCodeToPdf', verb: 'Download PDF', view: 'html', all: true, least: 0, input: null, hint: 'Turn HTML code into a PDF.' }
    ]
  },
  {
    name: 'Many files',
    tools: [{ id: 'steps', name: 'Several steps in one go', short: 'Steps', icon: ListChecks, action: 'runSteps', verb: 'Do all steps and download', view: 'page', keep: true, hint: 'Build a list of steps once, save it, and use it on as many PDFs as you like.' }]
  }
];

export const TOOLS = Object.fromEntries(TOOL_GROUPS.flatMap((g) => g.tools).map((t) => [t.id, { ...t, input: t.input === undefined ? PDF : t.input }]));
export const TOOL_COUNT = Object.keys(TOOLS).length;

export const GOALS = [
  { tool: 'organize', title: 'Arrange or remove pages', text: 'See every page and drag it into place' },
  { tool: 'merge', title: 'Join PDFs', text: 'Many files into one, in your order' },
  { tool: 'sign', title: 'Sign a PDF', text: 'Draw, type or photograph it' },
  { tool: 'compress', title: 'Make a PDF smaller', text: 'Get under a KB limit' },
  { tool: 'pdf2excel', title: 'Get a table into Excel', text: 'Works with scans too' },
  { tool: 'forms', title: 'Fill a form', text: 'One, or a whole list from Excel' },
  { tool: 'redact', title: 'Black out private details', text: 'Names, phone and Aadhaar numbers' },
  { tool: 'split', title: 'Split by student', text: 'A new file at each register number' }
];

/** Tools that can be a step in a list, with the order they usually make sense in. */
export const STEP_TOOLS = ['cleanScan', 'searchable', 'rotate', 'pageSize', 'printLayout', 'watermark', 'headerFooter', 'pageNumbers', 'removeHidden', 'compress', 'pdf2pdfa', 'protect'];
export const READY_LISTS = [
  { name: 'Tidy a scan', steps: [['cleanScan'], ['searchable'], ['compress']] },
  { name: 'Ready to send out', steps: [['watermark'], ['pageNumbers'], ['removeHidden']] },
  { name: 'Small and locked', steps: [['compress'], ['protect']] }
];

export const DEFAULTS = {
  splitMode: 'every', splitRange: '1', splitEvery: 1, splitCuts: [], splitNames: {}, splitText: 'Register No', removePages: '', order: null,
  imgPageSize: 'a4', imgOrientation: 'auto', imgMargin: 20, sheetOrientation: 'auto',
  htmlCode: '<h1>Official Report</h1>\n<p>Type or paste your HTML here.</p>',
  imageFormat: 'jpg', imageDpi: 150, pageRange: '', excelLayout: 'single', textFormat: 'txt', ocr: 'eng',
  items: [],
  wmKind: 'text', wmText: 'CONFIDENTIAL', wmSize: 48, wmColor: '#dc2626', wmOpacity: 25, wmPosition: 'diagonal', wmImage: null, wmImageSize: 50,
  rotateAngle: 90, pnPosition: 'bottom-center', pnFormat: 'Page {n} of {total}', pnStart: 1, pnSize: 10,
  hf: { 'top-left': '', 'top-center': '{file}', 'top-right': '', 'bottom-left': '{date}', 'bottom-center': '', 'bottom-right': 'Page {page} of {total}' }, hfSize: 9, hfColor: '#404040', hfLine: true,
  cropTop: 30, cropBottom: 30, cropLeft: 30, cropRight: 30,
  psPaper: 'a4', psTurn: 'auto', psMargin: 0, plKind: '2', plPaper: 'a4', plGap: 10, plLines: true,
  csLook: 'grey', csStraight: true, csText: false,
  redactBoxes: [], redactTerms: '', redactPatterns: [], hdNotes: true,
  password: '', password2: '', allowPrinting: true, allowCopying: true, allowEditing: true,
  form: {}, formFlatten: false, compressLevel: 'medium', compressKB: 500,
  steps: []
};
/** Settings that belong to one file. They are kept with that file; the rest is shared. */
export const PER_FILE = ['items', 'order', 'removePages', 'redactBoxes', 'splitCuts', 'splitNames', 'form'];

const KEY = 'rs_pdf_step_lists_v1';
export const loadLists = () => {
  try {
    const lists = JSON.parse(localStorage.getItem(KEY));
    return Array.isArray(lists) ? lists.filter((l) => l?.name && Array.isArray(l.steps)) : [];
  } catch {
    return [];
  }
};
/** Passwords and pictures are never written to the browser's storage. */
export const saveLists = (lists) => {
  try {
    localStorage.setItem(KEY, JSON.stringify(lists.map((l) => ({ name: l.name, steps: l.steps.map(([tool, opts]) => [tool, { ...opts, password: '', password2: '', wmImage: null }]) }))));
    return true;
  } catch {
    return false;
  }
};
