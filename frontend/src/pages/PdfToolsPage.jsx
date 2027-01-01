// The PDF, Excel and Word libraries load when a tool runs, so this page opens quickly.
import { useMemo, useRef, useState } from 'react';
import ToolTopBar from '../components/ToolTopBar';
import PdfPagePreview from '../components/pdf/PdfPagePreview';
import PdfPageGrid from '../components/pdf/PdfPageGrid';
import ScanCamera from '../components/pdf/ScanCamera';
import {
  FileText, Layers, Scissors, Minimize2, Image as ImageIcon, RotateCw, Type, Hash, Trash2, Lock, Unlock, PenTool,
  Download, Upload, ArrowUp, ArrowDown, X, FileCheck, FileSpreadsheet, FileCode, Camera, EyeOff, Crop, GitCompare,
  Wrench, Archive, CheckSquare, FileEdit, Search, Presentation, Copy
} from 'lucide-react';

const CATEGORIES = ['All', 'Organize', 'Convert to PDF', 'Convert from PDF', 'Edit & Security'];

const ALL_PDF_TOOLS = [
  // 1. Organize
  { id: 'merge', name: 'Merge PDF', category: 'Organize', icon: Layers, hint: 'Combine multiple PDF files into a single document in any order' },
  { id: 'split', name: 'Split PDF', category: 'Organize', icon: Scissors, hint: 'Take out some pages, or save every page as its own file' },
  { id: 'organize', name: 'Organize PDF', category: 'Organize', icon: Layers, hint: 'Move, turn, copy or remove pages' },
  { id: 'deletePages', name: 'Remove Pages', category: 'Organize', icon: Trash2, hint: "Click the pages you don't want" },
  { id: 'scan', name: 'Scan to PDF', category: 'Organize', icon: Camera, hint: 'Photograph pages with the camera, or add photos, and save them as one PDF' },

  // 2. Convert to PDF
  { id: 'jpg2pdf', name: 'JPG / Images to PDF', category: 'Convert to PDF', icon: ImageIcon, hint: 'Put JPG, PNG or WebP images into one PDF' },
  { id: 'word2pdf', name: 'Word to PDF', category: 'Convert to PDF', icon: FileText, hint: 'Convert a .docx file with its headings, tables and pictures' },
  { id: 'excel2pdf', name: 'Excel to PDF', category: 'Convert to PDF', icon: FileSpreadsheet, hint: 'Convert every sheet of an Excel or CSV file to PDF tables' },
  { id: 'ppt2pdf', name: 'PowerPoint to PDF', category: 'Convert to PDF', icon: Presentation, hint: 'Convert each slide of a .pptx file to a PDF page' },
  { id: 'html2pdf', name: 'HTML to PDF', category: 'Convert to PDF', icon: FileCode, hint: 'Turn HTML code into a PDF' },

  // 3. Convert from PDF
  { id: 'pdf2jpg', name: 'PDF to JPG / PNG', category: 'Convert from PDF', icon: ImageIcon, hint: 'Save pages as pictures' },
  { id: 'pdf2excel', name: 'PDF to Excel', category: 'Convert from PDF', icon: FileSpreadsheet, hint: 'Copy tables and text into an Excel file' },
  { id: 'pdf2word', name: 'PDF to Word', category: 'Convert from PDF', icon: FileText, hint: 'Copy text and tables into a Word file you can edit' },
  { id: 'pdf2text', name: 'PDF to Text / OCR', category: 'Convert from PDF', icon: Search, hint: 'Copy the text, including from scanned pages in English or Malayalam' },
  { id: 'pdf2pdfa', name: 'PDF to PDF/A', category: 'Convert from PDF', icon: Archive, hint: 'Save in the PDF/A-2b format used for long-term records' },

  // 4. Edit & Security
  { id: 'edit', name: 'Edit PDF', category: 'Edit & Security', icon: FileEdit, hint: 'Write text on a page. Click the page to choose the place' },
  { id: 'watermark', name: 'Watermark PDF', category: 'Edit & Security', icon: Type, hint: 'Put text such as CONFIDENTIAL across the pages' },
  { id: 'rotate', name: 'Rotate PDF', category: 'Edit & Security', icon: RotateCw, hint: 'Turn all pages, or only some' },
  { id: 'pageNumbers', name: 'Page Numbers', category: 'Edit & Security', icon: Hash, hint: 'Number the pages at the top or bottom' },
  { id: 'crop', name: 'Crop PDF', category: 'Edit & Security', icon: Crop, hint: 'Trim the margins. Drag on the page to choose what stays' },
  { id: 'redact', name: 'Redact PDF', category: 'Edit & Security', icon: EyeOff, hint: 'Black out names or numbers and delete them from the file' },
  { id: 'sign', name: 'Sign PDF', category: 'Edit & Security', icon: PenTool, hint: 'Place a signature or seal image on the page' },
  { id: 'protect', name: 'Protect PDF', category: 'Edit & Security', icon: Lock, hint: 'Lock a PDF with a password' },
  { id: 'unlock', name: 'Unlock PDF', category: 'Edit & Security', icon: Unlock, hint: 'Save a copy without the password. You need to know the password' },
  { id: 'compare', name: 'Compare PDF', category: 'Edit & Security', icon: GitCompare, hint: 'See what changed between two PDFs, side by side' },
  { id: 'forms', name: 'PDF Forms', category: 'Edit & Security', icon: CheckSquare, hint: 'Fill in a PDF form, or copy its answers to Excel' },
  { id: 'compress', name: 'Compress PDF', category: 'Edit & Security', icon: Minimize2, hint: 'Make a PDF smaller' },
  { id: 'repair', name: 'Repair PDF', category: 'Edit & Security', icon: Wrench, hint: 'Recover the pages of a damaged PDF' }
];


const INPUTS = {
  jpg2pdf: { accept: 'image/*', label: 'images', multiple: true },
  scan: { accept: 'image/*', label: 'photos of pages', multiple: true },
  excel2pdf: { accept: '.xlsx,.xls,.xlsm,.csv', label: 'Excel or CSV files', multiple: true },
  word2pdf: { accept: '.docx', label: 'Word files (.docx)', multiple: true },
  ppt2pdf: { accept: '.pptx', label: 'PowerPoint files (.pptx)', multiple: true },
  html2pdf: null
};
const PDF_INPUT = { accept: '.pdf,application/pdf', label: 'PDF files', multiple: true };
const ONE_PDF = { accept: '.pdf,application/pdf', label: 'a PDF file', multiple: false };
// These work on one file at a time because the pages are shown on screen
const ONE_FILE_TOOLS = new Set(['organize', 'deletePages', 'edit', 'crop', 'redact', 'sign', 'forms']);
const inputFor = (id) => (id in INPUTS ? INPUTS[id] : ONE_FILE_TOOLS.has(id) ? ONE_PDF : PDF_INPUT);

const DEFAULTS = {
  splitMode: 'range', splitRange: '1', removePages: '', order: null,
  imgPageSize: 'a4', imgOrientation: 'auto', imgMargin: 20, sheetOrientation: 'auto',
  htmlCode: '<h1>Official Report</h1>\n<p>Type or paste your HTML here.</p>',
  imageFormat: 'jpg', imageDpi: 150, pageRange: '', excelLayout: 'single', textFormat: 'txt', ocr: 'eng',
  editText: 'Approved by Controller of Examinations', editPages: '1', editX: 50, editY: 50, editSize: 14, editColor: '#000000',
  wmText: 'CONFIDENTIAL', wmSize: 48, wmColor: '#ff0000', wmOpacity: 25, wmPosition: 'diagonal',
  rotateAngle: 90, pnPosition: 'bottom-center', pnFormat: 'Page {n} of {total}', pnStart: 1, pnSize: 10,
  cropTop: 30, cropBottom: 30, cropLeft: 30, cropRight: 30,
  redactBoxes: [], redactTerms: '',
  sigImage: null, sigPages: '1', sigX: 350, sigY: 80, sigWidth: 150,
  password: '', password2: '', allowPrinting: true, allowCopying: true, allowEditing: true,
  formValues: null, formFields: null, formFlatten: false, compressLevel: 'medium'
};
// Typed for one file, so these are cleared when the file changes
const PER_FILE = ['removePages', 'order', 'redactBoxes', 'formValues', 'formFields', 'password', 'password2'];

const ACTIONS = {
  merge: ['merge', 'Merge files'],
  split: ['split', 'Split PDF'],
  organize: ['organize', 'Save new order'],
  deletePages: ['deletePages', 'Remove pages'],
  scan: ['imagesToPdf', 'Save as PDF'],
  jpg2pdf: ['imagesToPdf', 'Make PDF'],
  word2pdf: ['wordToPdf', 'Convert to PDF'],
  excel2pdf: ['excelToPdf', 'Convert to PDF'],
  ppt2pdf: ['pptToPdf', 'Convert to PDF'],
  html2pdf: ['htmlCodeToPdf', 'Make PDF'],
  pdf2jpg: ['pdfToImages', 'Save pages as pictures'],
  pdf2excel: ['pdfToExcel', 'Convert to Excel'],
  pdf2word: ['pdfToWord', 'Convert to Word'],
  pdf2text: ['pdfToText', 'Copy the text'],
  pdf2pdfa: ['toPdfA', 'Save as PDF/A'],
  edit: ['addText', 'Add the text'],
  watermark: ['watermark', 'Add watermark'],
  rotate: ['rotate', 'Turn pages'],
  pageNumbers: ['pageNumbers', 'Add page numbers'],
  crop: ['crop', 'Crop pages'],
  redact: ['redact', 'Black out and save'],
  sign: ['sign', 'Stamp signature'],
  protect: ['protect', 'Lock with password'],
  unlock: ['unlock', 'Remove password'],
  compare: ['comparePdfs', 'Compare files'],
  forms: ['fillForm', 'Save filled form'],
  compress: ['compress', 'Make smaller'],
  repair: ['repair', 'Repair PDF']
};
const TAKES_ALL_FILES = new Set(['merge', 'jpg2pdf', 'scan', 'compare', 'html2pdf']);

const Field = ({ label, hint, children }) => (
  <div className="form-group">
    <label>{label}</label>
    {children}
    {hint && <span style={{ fontSize: '11.5px', color: 'var(--muted)' }}>{hint}</span>}
  </div>
);

export default function PdfToolsPage() {
  const [selectedCategory, setSelectedCategory] = useState('All');
  const [activeTool, setActiveTool] = useState('merge');
  const [pdfFiles, setPdfFiles] = useState([]);
  const [status, setStatusState] = useState({ text: 'Ready', type: 'info' });
  const [isProcessing, setIsProcessing] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [opts, setOpts] = useState(DEFAULTS);
  const [result, setResult] = useState(null);
  const [comparison, setComparison] = useState(null);
  const [pageInfo, setPageInfo] = useState(null);
  const runId = useRef(0);

  const tool = ALL_PDF_TOOLS.find((t) => t.id === activeTool);
  const input = inputFor(activeTool);
  const file = pdfFiles[0] || null;
  const setStatus = (text, type = 'info') => setStatusState({ text, type });
  const set = (patch) => { setOpts((o) => ({ ...o, ...patch })); };
  const clearResult = () => { setResult(null); setComparison(null); };

  const loadFormFields = async (chosen) => {
    try {
      const { readForm } = await import('../utils/pdf/tools');
      const fields = await readForm(chosen);
      set({ formFields: fields, formValues: Object.fromEntries(fields.filter((f) => f.type !== 'other').map((f) => [f.name, f.value])) });
      setStatus(fields.length ? `${fields.length} form fields found` : 'This PDF has no form fields', fields.length ? 'success' : 'warning');
    } catch (err) {
      setStatus(err.message, 'error');
    }
  };

  const takeFiles = (chosen, toolId = activeTool) => {
    const many = inputFor(toolId)?.multiple;
    setPdfFiles((prev) => (many ? [...prev, ...chosen] : chosen.slice(0, 1)));
    setOpts((o) => ({ ...o, ...Object.fromEntries(PER_FILE.map((k) => [k, DEFAULTS[k]])) }));
    clearResult();
    setStatus(chosen.length === 1 ? `${chosen[0].name} added` : `${chosen.length} files added`, 'success');
    if (toolId === 'forms') loadFormFields(chosen[0]);
  };

  const handleFileUpload = (e) => {
    const chosen = Array.from(e.target.files);
    e.target.value = ''; // so the same file can be chosen again
    if (chosen.length) takeFiles(chosen);
  };

  const changeTool = (id) => {
    if (id === activeTool) return;
    runId.current += 1;
    setIsProcessing(false);
    const next = inputFor(id);
    // Keep the file when the next tool can use it too
    const keep = next && input && next.accept === input.accept ? (next.multiple ? pdfFiles : pdfFiles.slice(0, 1)) : [];
    setActiveTool(id);
    setPdfFiles(keep);
    setOpts((o) => ({ ...o, ...Object.fromEntries(PER_FILE.map((k) => [k, DEFAULTS[k]])) }));
    clearResult();
    setStatus('Ready');
    if (id === 'forms' && keep.length) loadFormFields(keep[0]);
  };

  const removeFile = (index) => { setPdfFiles((prev) => prev.filter((_, i) => i !== index)); clearResult(); };
  const moveFile = (index, step) => {
    setPdfFiles((prev) => {
      const copy = [...prev];
      const [item] = copy.splice(index, 1);
      copy.splice(index + step, 0, item);
      return copy;
    });
  };

  const saveBlob = ({ name, bytes, type }) => {
    const url = URL.createObjectURL(new Blob([bytes], { type }));
    const a = document.createElement('a');
    a.href = url;
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  };

  const finish = async (out) => {
    let download = out.files[0];
    if (out.files.length > 1) {
      const { default: JSZip } = await import('jszip');
      const zip = new JSZip();
      const used = new Set();
      for (const f of out.files) {
        let name = f.name;
        for (let n = 2; used.has(name); n++) name = f.name.replace(/(\.[^.]+)$/, `_${n}$1`);
        used.add(name);
        zip.file(name, f.bytes);
      }
      download = { name: out.zipName || 'pdf_tools_files.zip', bytes: await zip.generateAsync({ type: 'uint8array' }), type: 'application/zip' };
    }
    saveBlob(download);
    setResult({ download, message: out.message, text: out.text });
    setStatus('Done', 'success');
  };

  const run = async (action = ACTIONS[activeTool][0]) => {
    const id = ++runId.current;
    const alive = () => runId.current === id;
    const progress = (text) => { if (alive()) setStatus(text); };
    setIsProcessing(true);
    clearResult();
    setStatus('Working…');
    try {
      const tools = await import('../utils/pdf/tools');
      if (action === 'comparePdfs') {
        const pages = await tools.comparePdfs(pdfFiles, progress);
        if (!alive()) return;
        setComparison({ pages, names: pdfFiles.map((f) => f.name) });
        const changed = pages.filter((p) => !p.left || !p.right || p.removed.length || p.added.length || p.pictureChanged).length;
        setStatus(changed ? `${changed} of ${pages.length} pages differ` : 'No differences found', 'success');
        return;
      }
      if (TAKES_ALL_FILES.has(activeTool) || pdfFiles.length === 1) {
        const out = await tools[action](pdfFiles, opts, progress);
        if (alive()) await finish(out);
        return;
      }
      // Several files: one failing file does not stop the others
      const files = [];
      const failed = [];
      let text = '';
      for (const [i, one] of pdfFiles.entries()) {
        progress(`File ${i + 1} of ${pdfFiles.length}`);
        try {
          const out = await tools[action]([one], opts, (t) => progress(`File ${i + 1} of ${pdfFiles.length}: ${t}`));
          files.push(...out.files);
          if (out.text) text += `${out.text}\n\n`;
        } catch (err) {
          failed.push(`${one.name}: ${err.message}`);
        }
        if (!alive()) return;
      }
      if (!files.length) throw new Error(failed.join(' '));
      await finish({ files, text, message: `${pdfFiles.length - failed.length} of ${pdfFiles.length} files done.${failed.length ? ` Not done: ${failed.join(' ')}` : ''}` });
    } catch (err) {
      if (!alive()) return;
      console.warn(err);
      setStatus('Not done', 'error');
      setResult({ error: err.message || 'Something went wrong with this file.' });
    } finally {
      if (alive()) setIsProcessing(false);
    }
  };

  const filteredTools = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return ALL_PDF_TOOLS.filter((t) => (q || selectedCategory === 'All' || t.category === selectedCategory) && (!q || `${t.name} ${t.hint}`.toLowerCase().includes(q)));
  }, [searchQuery, selectedCategory]);

  const number = (key, extra = {}) => <input type="number" value={opts[key]} onChange={(e) => set({ [key]: e.target.value === '' ? '' : Number(e.target.value) })} {...extra} />;
  const textInput = (key, extra = {}) => <input type="text" value={opts[key]} onChange={(e) => set({ [key]: e.target.value })} {...extra} />;
  const select = (key, options) => (
    <select value={opts[key]} onChange={(e) => set({ [key]: e.target.value })}>
      {options.map(([value, label]) => <option key={value} value={value}>{label}</option>)}
    </select>
  );
  const check = (key, label) => (
    <label style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '12.5px', cursor: 'pointer' }}>
      <input type="checkbox" checked={opts[key]} onChange={(e) => set({ [key]: e.target.checked })} style={{ width: 'auto' }} /> {label}
    </label>
  );
  const pagesField = (key = 'pageRange', label = 'Pages') => <Field label={label} hint="Empty means every page">{textInput(key, { placeholder: 'Such as 1-3, 5' })}</Field>;
  const ocrField = <Field label="Read scanned pages" hint="Scans are read on this computer. Check names and numbers afterwards.">{select('ocr', [['eng', 'Yes, English'], ['eng+mal', 'Yes, English and Malayalam'], ['off', 'No']])}</Field>;
  const colour = (key) => <input type="color" value={opts[key]} onChange={(e) => set({ [key]: e.target.value })} style={{ height: '34px', padding: '2px' }} />;

  const minFiles = activeTool === 'merge' || activeTool === 'compare' ? 2 : input ? 1 : 0;
  const removeList = opts.removePages.split(',').map((p) => Number(p) - 1).filter((n) => n >= 0);
  const blocked =
    pdfFiles.length < minFiles ? (minFiles === 2 ? 'Add two files first' : 'Add a file first')
      : activeTool === 'compare' && pdfFiles.length > 2 ? 'Keep only two files'
        : activeTool === 'sign' && !opts.sigImage ? 'Choose the signature image'
          : activeTool === 'redact' && !opts.redactBoxes.length && !opts.redactTerms.trim() ? 'Draw a box or type some text'
            : activeTool === 'deletePages' && !opts.removePages ? 'Click the pages to remove'
              : activeTool === 'organize' && !opts.order?.length ? 'Opening the pages'
                : activeTool === 'protect' && !opts.password ? 'Type a password'
                  : activeTool === 'forms' && !opts.formFields?.length ? 'No form fields in this file' : '';

  const settings = {
    merge: <p style={{ fontSize: '12.5px', color: 'var(--muted)', margin: 0 }}>Files are joined in the order shown. Use the arrows to change it.</p>,
    split: (
      <>
        <Field label="How to split">{select('splitMode', [['range', 'Take some pages into one PDF'], ['each-range', 'One PDF for each range'], ['all', 'One PDF for every page']])}</Field>
        {opts.splitMode !== 'all' && <Field label="Pages" hint={opts.splitMode === 'each-range' ? 'Each part between commas becomes a file' : undefined}>{textInput('splitRange', { placeholder: 'Such as 1-3, 5' })}</Field>}
      </>
    ),
    deletePages: <Field label="Pages to remove">{textInput('removePages', { placeholder: 'Such as 2, 5' })}</Field>,
    jpg2pdf: (
      <>
        <Field label="Page size">{select('imgPageSize', [['a4', 'A4'], ['letter', 'US Letter'], ['fit', 'Same as the image']])}</Field>
        {opts.imgPageSize !== 'fit' && <Field label="Direction">{select('imgOrientation', [['auto', 'Match each image'], ['portrait', 'Portrait'], ['landscape', 'Landscape']])}</Field>}
        <Field label="Margin (points)">{number('imgMargin', { min: 0, max: 150 })}</Field>
      </>
    ),
    excel2pdf: <Field label="Direction" hint="Long tables get smaller text, and wide ones use A3">{select('sheetOrientation', [['auto', 'Choose by number of columns'], ['portrait', 'Portrait'], ['landscape', 'Landscape']])}</Field>,
    word2pdf: <p style={{ fontSize: '12.5px', color: 'var(--muted)', margin: 0 }}>Headings, tables, pictures and Malayalam text are kept. For an exact copy of a complex layout, use Save as PDF in Word.</p>,
    ppt2pdf: <p style={{ fontSize: '12.5px', color: 'var(--muted)', margin: 0 }}>Text, shapes, tables and pictures are kept. Charts and SmartArt are not; use PowerPoint for those.</p>,
    html2pdf: <Field label="HTML code"><textarea rows={12} value={opts.htmlCode} onChange={(e) => set({ htmlCode: e.target.value })} style={{ fontSize: '12px', fontFamily: 'monospace' }} /></Field>,
    pdf2jpg: (
      <>
        <Field label="Picture type">{select('imageFormat', [['jpg', 'JPG (smaller)'], ['png', 'PNG (sharper)']])}</Field>
        <Field label="Quality">{select('imageDpi', [[96, 'Screen (96 dpi)'], [150, 'Good (150 dpi)'], [300, 'Print (300 dpi)']])}</Field>
        {pagesField()}
      </>
    ),
    pdf2excel: (
      <>
        <Field label="Layout">{select('excelLayout', [['single', 'Everything in one sheet'], ['tables', 'Only the tables, in one sheet'], ['pages', 'One sheet for each page']])}</Field>
        {pagesField()}
        {ocrField}
      </>
    ),
    pdf2word: <>{pagesField()}{ocrField}</>,
    pdf2text: (
      <>
        <Field label="Save as">{select('textFormat', [['txt', 'Text file (.txt)'], ['csv', 'Table file (.csv)']])}</Field>
        {pagesField()}
        {ocrField}
      </>
    ),
    edit: (
      <>
        <Field label="Text"><textarea rows={3} value={opts.editText} onChange={(e) => set({ editText: e.target.value })} /></Field>
        <div className="form-row">
          <Field label="Size">{number('editSize', { min: 4, max: 200 })}</Field>
          <Field label="Colour">{colour('editColor')}</Field>
        </div>
        <div className="form-row">
          <Field label="From left">{number('editX')}</Field>
          <Field label="From bottom">{number('editY')}</Field>
        </div>
        {pagesField('editPages', 'Write on pages')}
      </>
    ),
    watermark: (
      <>
        <Field label="Text">{textInput('wmText')}</Field>
        <Field label="Place">{select('wmPosition', [['diagonal', 'Slanted across the middle'], ['center', 'Straight in the middle'], ['tile', 'Repeated over the page'], ['top', 'Top'], ['bottom', 'Bottom']])}</Field>
        <div className="form-row">
          <Field label="Size">{number('wmSize', { min: 6, max: 300 })}</Field>
          <Field label="Colour">{colour('wmColor')}</Field>
        </div>
        <Field label={`Strength: ${opts.wmOpacity}%`}><input type="range" min="5" max="100" step="5" value={opts.wmOpacity} onChange={(e) => set({ wmOpacity: Number(e.target.value) })} /></Field>
        {pagesField()}
      </>
    ),
    rotate: <><Field label="Turn">{select('rotateAngle', [[90, 'Right (90°)'], [180, 'Upside down (180°)'], [270, 'Left (90°)']])}</Field>{pagesField()}</>,
    pageNumbers: (
      <>
        <Field label="Place">{select('pnPosition', [['bottom-center', 'Bottom centre'], ['bottom-right', 'Bottom right'], ['bottom-left', 'Bottom left'], ['top-center', 'Top centre'], ['top-right', 'Top right'], ['top-left', 'Top left']])}</Field>
        <Field label="Style">{select('pnFormat', [['Page {n} of {total}', 'Page 1 of 10'], ['{n} / {total}', '1 / 10'], ['{n}', '1'], ['- {n} -', '- 1 -']])}</Field>
        <div className="form-row">
          <Field label="Start from">{number('pnStart', { min: 0 })}</Field>
          <Field label="Size">{number('pnSize', { min: 5, max: 40 })}</Field>
        </div>
        {pagesField()}
      </>
    ),
    crop: (
      <>
        <div className="form-row"><Field label="Top">{number('cropTop', { min: 0 })}</Field><Field label="Bottom">{number('cropBottom', { min: 0 })}</Field></div>
        <div className="form-row"><Field label="Left">{number('cropLeft', { min: 0 })}</Field><Field label="Right">{number('cropRight', { min: 0 })}</Field></div>
        <span style={{ fontSize: '11.5px', color: 'var(--muted)' }}>In points. 72 points is one inch.</span>
        {pagesField()}
      </>
    ),
    redact: (
      <>
        <Field label="Text to black out on every page" hint="One name or number on each line"><textarea rows={4} value={opts.redactTerms} onChange={(e) => set({ redactTerms: e.target.value })} /></Field>
        <div style={{ fontSize: '12.5px' }}>
          {opts.redactBoxes.length ? `${opts.redactBoxes.length} box${opts.redactBoxes.length === 1 ? '' : 'es'} drawn` : 'Or drag on the page to draw black boxes.'}
          {opts.redactBoxes.length > 0 && <button type="button" className="ui-btn ui-btn--sm" style={{ marginLeft: '8px' }} onClick={() => set({ redactBoxes: opts.redactBoxes.slice(0, -1) })}>Undo last box</button>}
        </div>
      </>
    ),
    sign: (
      <>
        <Field label="Signature or seal image">
          <input type="file" data-no-drop accept="image/*" onChange={(e) => set({ sigImage: e.target.files[0] || null })} />
        </Field>
        <Field label="Width (points)">{number('sigWidth', { min: 10, max: 800 })}</Field>
        <div className="form-row"><Field label="From left">{number('sigX')}</Field><Field label="From bottom">{number('sigY')}</Field></div>
        {pagesField('sigPages', 'Stamp on pages')}
        <span style={{ fontSize: '11.5px', color: 'var(--muted)' }}>This places a picture. It is not a certificate-based digital signature.</span>
      </>
    ),
    protect: (
      <>
        <Field label="Password"><input type="password" autoComplete="new-password" value={opts.password} onChange={(e) => set({ password: e.target.value })} /></Field>
        <Field label="Type it again"><input type="password" autoComplete="new-password" value={opts.password2} onChange={(e) => set({ password2: e.target.value })} /></Field>
        {check('allowPrinting', 'Allow printing')}
        {check('allowCopying', 'Allow copying text')}
        {check('allowEditing', 'Allow changes')}
      </>
    ),
    unlock: <Field label="Password" hint="Leave empty if the file opens without one but blocks printing or copying"><input type="password" autoComplete="off" value={opts.password} onChange={(e) => set({ password: e.target.value })} /></Field>,
    forms: (
      <>
        {check('formFlatten', 'Lock the answers so they cannot be changed')}
        <button type="button" className="secondary" disabled={!opts.formFields?.length || isProcessing} onClick={() => run('exportForm')}><FileSpreadsheet size={14} /> Copy answers to Excel</button>
      </>
    ),
    compress: <Field label="How small">{select('compressLevel', [['light', 'Light: best picture quality'], ['medium', 'Medium: good for email'], ['strong', 'Smallest: pages become pictures']])}</Field>,
    pdf2pdfa: <p style={{ fontSize: '12.5px', color: 'var(--muted)', margin: 0 }}>If the file has fonts or features PDF/A does not allow, its pages are saved as pictures.</p>,
    repair: <p style={{ fontSize: '12.5px', color: 'var(--muted)', margin: 0 }}>Rebuilds the file from the pages that can still be read.</p>,
    organize: <button type="button" className="secondary" disabled={!opts.order} onClick={() => set({ order: Array.from({ length: pageInfo?.pages || 0 }, (_, index) => ({ index, turn: 0 })) })}>Back to the original order</button>
  };
  settings.scan = settings.jpg2pdf;

  const pageCountReady = (pages) => {
    setPageInfo({ pages });
    setOpts((o) => (o.order || activeTool !== 'organize' ? o : { ...o, order: Array.from({ length: pages }, (_, index) => ({ index, turn: 0 })) }));
  };
  const sigUrl = useMemo(() => (opts.sigImage ? URL.createObjectURL(opts.sigImage) : ''), [opts.sigImage]);

  const preview = () => {
    if (!file) return null;
    if (activeTool === 'organize') return <PdfPageGrid file={file} order={opts.order} onOrder={(order) => set({ order })} onReady={pageCountReady} />;
    if (activeTool === 'deletePages') {
      return <PdfPageGrid file={file} selected={removeList} onReady={pageCountReady} onToggle={(i) => set({ removePages: (removeList.includes(i) ? removeList.filter((n) => n !== i) : [...removeList, i]).sort((a, b) => a - b).map((n) => n + 1).join(', ') })} />;
    }
    if (activeTool === 'edit') {
      return (
        <PdfPagePreview
          file={file} hint="Click the page where the text should start." onPageInfo={setPageInfo}
          onPlace={(x, y, page) => set({ editX: Math.round(x), editY: Math.round(y), editPages: String(page + 1) })}
          marks={[{ x: opts.editX, y: opts.editY - (opts.editText.split('\n').length - 1) * opts.editSize * 1.25 - opts.editSize * 0.25, w: pageInfo?.width ? pageInfo.width - opts.editX : 200, ink: opts.editColor, content: <svg viewBox={`0 0 ${(pageInfo?.width || 600) - opts.editX} ${opts.editText.split('\n').length * opts.editSize * 1.25}`} style={{ display: 'block', width: '100%', overflow: 'visible' }}>{opts.editText.split('\n').map((line, i) => <text key={i} x="0" y={(i + 1) * opts.editSize * 1.25 - opts.editSize * 0.25} fontSize={opts.editSize} fontFamily="Helvetica, Arial, sans-serif" fill={opts.editColor}>{line}</text>)}</svg> }]}
        />
      );
    }
    if (activeTool === 'sign') {
      return (
        <PdfPagePreview
          file={file} hint={opts.sigImage ? 'Click the page where the bottom left corner of the signature should be.' : 'Choose the signature image on the right, then click the page to place it.'} onPageInfo={setPageInfo}
          onPlace={(x, y, page) => set({ sigX: Math.round(x), sigY: Math.round(y), sigPages: String(page + 1) })}
          marks={sigUrl ? [{ x: opts.sigX, y: opts.sigY, w: opts.sigWidth, border: '1px dashed var(--accent)', content: <img src={sigUrl} alt="" style={{ display: 'block', width: '100%' }} /> }] : []}
        />
      );
    }
    if (activeTool === 'redact') {
      return <PdfPagePreview file={file} hint="Drag over anything that must be hidden." onDraw={(box) => set({ redactBoxes: [...opts.redactBoxes, box] })} marks={opts.redactBoxes.map((b) => ({ ...b, color: '#000' }))} />;
    }
    if (activeTool === 'crop') {
      const w = pageInfo?.width;
      const h = pageInfo?.height;
      return (
        <PdfPagePreview
          file={file} hint="Drag over the part to keep." onPageInfo={setPageInfo}
          onDraw={(b) => set({ cropLeft: Math.round(b.x), cropBottom: Math.round(b.y), cropRight: Math.round(w - b.x - b.w), cropTop: Math.round(h - b.y - b.h) })}
          marks={w ? [{ x: opts.cropLeft, y: opts.cropBottom, w: Math.max(1, w - opts.cropLeft - opts.cropRight), h: Math.max(1, h - opts.cropTop - opts.cropBottom), border: '2px dashed var(--accent)' }] : []}
        />
      );
    }
    if (activeTool === 'forms' && opts.formFields?.length) {
      const setValue = (name, value) => set({ formValues: { ...opts.formValues, [name]: value } });
      return (
        <div className="card" style={{ margin: 0, padding: '14px 18px', display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(230px, 1fr))', gap: '10px 16px' }}>
          {opts.formFields.map((f) => (
            <Field key={f.name} label={f.name}>
              {f.type === 'check' ? <input type="checkbox" aria-label={f.name} disabled={f.readOnly} checked={Boolean(opts.formValues[f.name])} onChange={(e) => setValue(f.name, e.target.checked)} style={{ width: 'auto', alignSelf: 'flex-start' }} />
                : f.type === 'choice' ? <select aria-label={f.name} disabled={f.readOnly} value={opts.formValues[f.name]} onChange={(e) => setValue(f.name, e.target.value)}><option value="">Not chosen</option>{f.options.map((o) => <option key={o}>{o}</option>)}</select>
                  : f.type === 'long' ? <textarea rows={2} aria-label={f.name} disabled={f.readOnly} value={opts.formValues[f.name]} onChange={(e) => setValue(f.name, e.target.value)} />
                    : f.type === 'text' ? <input type="text" aria-label={f.name} disabled={f.readOnly} value={opts.formValues[f.name]} onChange={(e) => setValue(f.name, e.target.value)} />
                      : <span style={{ fontSize: '12px', color: 'var(--muted)' }}>Cannot be filled here</span>}
            </Field>
          ))}
        </div>
      );
    }
    return null;
  };

  const ActionIcon = tool.icon;

  return (
    <div style={{ display: 'flex', flexDirection: 'column', height: '100vh', width: '100%', overflow: 'hidden', background: 'var(--bg)', color: 'var(--ink)' }}>
      <ToolTopBar
        title="PDF Tools"
        subtitle="Everything runs on this computer. Files are never uploaded."
        icon={FileText}
        badge={`${ALL_PDF_TOOLS.length} tools`}
        maxWidth={null}
        actions={<span role="status" className={`og-status-pill is-${status.type}`} title={status.text}>{status.text}</span>}
      />

      <div className="pdf-tools-layout">
        <aside className="pdf-tools-list">
          <div style={{ position: 'relative' }}>
            <input
              type="text" placeholder="Search PDF tools..." aria-label="Search PDF tools" value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              style={{ width: '100%', padding: '6px 8px 6px 28px', fontSize: '12.5px' }}
            />
            <Search size={14} color="var(--muted)" style={{ position: 'absolute', left: '8px', top: '9px' }} />
          </div>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '4px' }}>
            {CATEGORIES.map((cat) => (
              <button
                key={cat} type="button" aria-pressed={selectedCategory === cat} onClick={() => { setSelectedCategory(cat); setSearchQuery(''); }}
                style={{ padding: '3px 8px', fontSize: '11px', borderRadius: '12px', border: '1px solid', borderColor: selectedCategory === cat ? 'var(--accent)' : 'var(--line)', background: selectedCategory === cat ? 'var(--accent)' : 'transparent', color: selectedCategory === cat ? 'white' : 'var(--muted)', fontWeight: 600 }}
              >
                {cat}
              </button>
            ))}
          </div>
          <div className="pdf-tools-buttons">
            {filteredTools.map((t) => {
              const Icon = t.icon;
              const isSelected = activeTool === t.id;
              return (
                <button
                  key={t.id} type="button" title={t.hint} aria-current={isSelected} onClick={() => changeTool(t.id)}
                  style={{ display: 'flex', alignItems: 'center', gap: '10px', padding: '7px 10px', borderRadius: '6px', border: '1px solid', borderColor: isSelected ? 'var(--accent)' : 'transparent', background: isSelected ? 'var(--accent-soft)' : 'transparent', color: isSelected ? 'var(--accent)' : 'var(--ink)', textAlign: 'left', fontSize: '12.5px', fontWeight: isSelected ? 700 : 500 }}
                >
                  <Icon size={15} />
                  <span style={{ flex: 1, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{t.name}</span>
                </button>
              );
            })}
            {!filteredTools.length && <span style={{ fontSize: '12.5px', color: 'var(--muted)' }}>No tool matches that search.</span>}
          </div>
        </aside>

        <main className="pdf-tools-main">
          <div style={{ maxWidth: comparison ? '1400px' : '900px', width: '100%', margin: '0 auto', display: 'flex', flexDirection: 'column', gap: '14px' }}>
            <div>
              <h2 style={{ margin: '0 0 2px', fontSize: '18px' }}>{tool.name}</h2>
              <p style={{ margin: 0, fontSize: '13px', color: 'var(--muted)' }}>{tool.hint}</p>
            </div>

            {result && (
              <div role="alert" style={{ padding: '12px 16px', borderRadius: '10px', background: result.error ? 'var(--danger-soft)' : 'var(--success-soft)', color: result.error ? 'var(--danger-ink)' : 'var(--success-ink)', fontSize: '13px', display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
                <span style={{ flex: 1, minWidth: '220px' }}>{result.error || <><strong>{result.download.name}</strong> downloaded. {result.message}</>}</span>
                {result.text && <button type="button" className="ui-btn ui-btn--sm" onClick={() => navigator.clipboard.writeText(result.text).then(() => setStatus('Text copied', 'success'), () => setStatus('The browser blocked copying', 'error'))}><Copy size={13} /> Copy text</button>}
                {result.download && <button type="button" className="ui-btn ui-btn--sm" onClick={() => saveBlob(result.download)}><Download size={13} /> Download again</button>}
              </div>
            )}

            {input && (
              <div className="card" style={{ padding: pdfFiles.length ? '12px' : '24px', margin: 0, textAlign: 'center', border: '1.5px dashed var(--accent)', background: 'var(--accent-soft)' }}>
                <input type="file" id="pdfUploadInput" accept={input.accept} multiple={input.multiple} onChange={handleFileUpload} style={{ display: 'none' }} />
                <label htmlFor="pdfUploadInput" style={{ cursor: 'pointer', display: 'flex', flexDirection: pdfFiles.length ? 'row' : 'column', justifyContent: 'center', alignItems: 'center', gap: '8px' }}>
                  <Upload size={pdfFiles.length ? 16 : 30} color="var(--accent)" />
                  <strong style={{ fontSize: '13.5px', color: 'var(--ink)' }}>
                    {!pdfFiles.length ? `Choose or drop ${activeTool === 'compare' ? 'two PDF files' : input.label}` : input.multiple ? 'Add more files' : 'Choose a different file'}
                  </strong>
                </label>
              </div>
            )}

            {activeTool === 'scan' && <ScanCamera count={pdfFiles.length} onCapture={(photo) => takeFiles([photo])} />}

            {pdfFiles.length > 0 && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                {pdfFiles.map((f, idx) => (
                  <div key={`${f.name}-${idx}`} style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '6px 10px', background: 'var(--panel)', border: '1px solid var(--line)', borderRadius: '6px' }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '8px', overflow: 'hidden' }}>
                      <FileCheck size={15} color="var(--accent)" />
                      <span style={{ fontSize: '12.5px', fontWeight: 600, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{f.name}</span>
                      <span style={{ fontSize: '11.5px', color: 'var(--muted)', whiteSpace: 'nowrap' }}>{f.size > 1048576 ? `${(f.size / 1048576).toFixed(1)} MB` : `${Math.max(1, Math.round(f.size / 1024))} KB`}</span>
                    </div>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                      {pdfFiles.length > 1 && TAKES_ALL_FILES.has(activeTool) && (
                        <>
                          <button type="button" className="secondary" aria-label={`Move ${f.name} up`} onClick={() => moveFile(idx, -1)} disabled={idx === 0} style={{ padding: '3px 6px' }}><ArrowUp size={12} /></button>
                          <button type="button" className="secondary" aria-label={`Move ${f.name} down`} onClick={() => moveFile(idx, 1)} disabled={idx === pdfFiles.length - 1} style={{ padding: '3px 6px' }}><ArrowDown size={12} /></button>
                        </>
                      )}
                      <button type="button" className="secondary" aria-label={`Remove ${f.name}`} onClick={() => removeFile(idx)} style={{ padding: '3px 6px' }}><X size={12} /></button>
                    </div>
                  </div>
                ))}
              </div>
            )}

            {preview()}

            {result?.text && <pre className="card" style={{ margin: 0, padding: '14px', maxHeight: '420px', overflow: 'auto', whiteSpace: 'pre-wrap', fontSize: '12.5px' }}>{result.text}</pre>}

            {comparison && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
                <div style={{ display: 'flex', gap: '12px', alignItems: 'center', flexWrap: 'wrap', fontSize: '12.5px' }}>
                  <span><span style={{ background: 'rgba(239,68,68,0.35)', padding: '0 8px' }} /> only in {comparison.names[0]}</span>
                  <span><span style={{ background: 'rgba(34,197,94,0.35)', padding: '0 8px' }} /> only in {comparison.names[1]}</span>
                  <button type="button" className="ui-btn ui-btn--sm" onClick={async () => { const { compareReport } = await import('../utils/pdf/tools'); saveBlob(compareReport(comparison.pages, comparison.names).files[0]); }}><Download size={13} /> Download the list</button>
                </div>
                {comparison.pages.map((p) => (
                  <section key={p.number}>
                    <h3 style={{ margin: '0 0 6px', fontSize: '14px' }}>
                      Page {p.number}: {!p.left || !p.right ? 'only in one file' : p.removed.length || p.added.length ? `${p.removed.length} words removed, ${p.added.length} added` : p.pictureChanged ? (p.noText ? 'looks different (scanned page, so words are not compared)' : 'same words, but the page looks different') : 'no difference'}
                    </h3>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '10px' }}>
                      {[p.left, p.right].map((src, i) => (src ? <img key={i} src={src} alt={`Page ${p.number} of ${comparison.names[i]}`} style={{ width: '100%', border: '1px solid var(--line)' }} /> : <div key={i} style={{ border: '1px dashed var(--line)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: 'var(--muted)', fontSize: '12.5px', minHeight: '120px' }}>No page {p.number} in this file</div>))}
                    </div>
                  </section>
                ))}
              </div>
            )}
          </div>
        </main>

        <aside className="pdf-tools-settings">
          {settings[activeTool]}
          <button type="button" disabled={Boolean(blocked) || isProcessing} onClick={() => run()} title={blocked}>
            <ActionIcon size={14} /> {isProcessing ? 'Working…' : ACTIONS[activeTool][1]}
          </button>
          {blocked && <span style={{ fontSize: '12px', color: 'var(--muted)' }}>{blocked}.</span>}
          {isProcessing && <button type="button" className="secondary" onClick={() => { runId.current += 1; setIsProcessing(false); setStatus('Stopped'); }}>Stop</button>}
        </aside>
      </div>
    </div>
  );
}
