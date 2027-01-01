// The PDF, Excel and Word libraries load when a tool runs, so this page opens quickly.
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { Camera, CheckCircle2, Copy, Download, FilePlus2, FileText, FileUp, Redo2, Search, TriangleAlert, Undo2, Unlock, X } from 'lucide-react';
import ToolTopBar from '../components/ToolTopBar';
import ScanCamera from '../components/pdf/ScanCamera';
import FileBoard, { FileFace } from '../components/pdf/FileBoard';
import PdfPagePreview, { usePageCanvas } from '../components/pdf/PdfPagePreview';
import { OrganizeGrid, RemoveGrid, SplitGrid, plainOrder } from '../components/pdf/PdfPageGrid';
import { CropLayer, FormLayer, ItemsLayer, RedactLayer } from '../components/pdf/overlays';
import { PANELS, useAbout } from '../components/pdf/panels';
import { DEFAULTS, GOALS, PER_FILE, TOOLS, TOOL_COUNT, TOOL_GROUPS } from '../components/pdf/catalog';
import usePdfDocument from '../components/pdf/usePdfDocument';
import usePdfWork, { newId } from '../components/pdf/usePdfWork';
import useLivePreview from '../components/pdf/useLivePreview';
import Dialog from '../components/image/Dialog';
import SignatureStudio from '../components/image/SignatureStudio';
import { toast } from '../components/ui/feedback';
import { fitText, pagesOrNone, splitParts } from '../utils/pdf/items';
import { fileMatchesAccept } from '../utils/fileDrop';
import { saveBlob, sizeText } from '../utils/image/encode';
import { cropCanvas, fileToCanvas, fromPixels, pixelsOf, shrinkToFit } from '../utils/image/canvas';
import { cleanSignature, inkBounds, looksLikePaper } from '../utils/image/signature';
import '../styles/image-tools.css';
import '../styles/pdf-tools.css';

const PDF_TYPE = 'application/pdf';
const ANY = '.pdf,application/pdf,image/*,.docx,.xlsx,.xls,.xlsm,.csv,.pptx';
const baseName = (name) => name.replace(/\.[^/.]+$/, '');
const plural = (n, word) => `${n} ${word}${n === 1 ? '' : 's'}`;
const loadTools = async () => {
  const [tools, extras] = await Promise.all([import('../utils/pdf/tools'), import('../utils/pdf/extras')]);
  return { ...tools, ...extras };
};
const runAction = (action) => async (...args) => (await loadTools())[action](...args);
const RUNNERS = Object.fromEntries(Object.values(TOOLS).map((t) => [t.id, runAction(t.action)]));
const readForm = async (file) => (await loadTools()).readForm(file);
const readHidden = async (file) => (await loadTools()).readHidden(file);

/** The tool a file most likely needs when none was chosen yet. */
const toolFor = (files) => {
  const first = files.find((f) => fileMatchesAccept(f, ANY));
  if (!first) return null;
  if (fileMatchesAccept(first, TOOLS.organize.input.accept)) return files.length > 1 ? 'merge' : 'organize';
  return ['jpg2pdf', 'word2pdf', 'excel2pdf', 'ppt2pdf'].find((id) => fileMatchesAccept(first, TOOLS[id].input.accept));
};
const HINTS = { crop: 'Drag to choose what stays', redact: 'Drag over anything to hide', sign: 'Drag it into place. Pull a corner to change its size', forms: 'Click a box and type' };
const STYLES = { text: { color: '#000000', size: 14 }, tick: { color: '#15803d', thick: 2.5 }, cross: { color: '#dc2626', thick: 2.5 }, pen: { color: '#12309a', thick: 2 }, highlight: { color: '#fde047' }, box: { color: '#dc2626', thick: 2 }, cover: { color: '#ffffff' } };

const LockedCard = ({ file, onOpen }) => {
  const [password, setPassword] = useState('');
  const [problem, setProblem] = useState('');
  const [busy, setBusy] = useState(false);
  const open = async (e) => {
    e.preventDefault();
    setBusy(true);
    try {
      const made = await (await loadTools()).unlock([file], { password });
      onOpen(made.files[0].bytes);
    } catch (err) {
      setProblem(err.message);
      setBusy(false);
    }
  };
  return (
    <form className="pt-locked" onSubmit={open}>
      <Unlock size={30} />
      <h2>{file.name} is locked</h2>
      <p>Type its password to open it here. Copies you save from here will not have the password.</p>
      <input type="password" autoFocus autoComplete="off" aria-label="Password" value={password} onChange={(e) => { setPassword(e.target.value); setProblem(''); }} />
      {problem && <p className="it-note is-warning" role="alert">{problem}</p>}
      <button type="submit" disabled={!password || busy}>{busy ? 'Opening…' : 'Open'}</button>
    </form>
  );
};

const Comparison = ({ result, onSave, onClose }) => {
  const [onlyChanged, setOnlyChanged] = useState(true);
  const differs = (p) => !p.left || !p.right || p.removed.length || p.added.length || p.pictureChanged;
  const changed = result.pages.filter(differs);
  const list = onlyChanged && changed.length ? changed : result.pages;
  return (
    <div className="pt-compare">
      <div className="pt-gridbar">
        <strong>{changed.length ? `${changed.length} of ${plural(result.pages.length, 'page')} differ` : 'No differences found'}</strong>
        <span><i className="is-old" /> only in {result.names[0]}</span>
        <span><i className="is-new" /> only in {result.names[1]}</span>
        <span className="pt-gridbar__end">
          {changed.length > 0 && changed.length < result.pages.length && <button type="button" className="it-link" onClick={() => setOnlyChanged(!onlyChanged)}>{onlyChanged ? 'Show every page' : 'Show only changes'}</button>}
          <button type="button" className="secondary" onClick={onSave}><Download size={14} /> Save the list</button>
          <button type="button" className="secondary" onClick={onClose}>Back to the files</button>
        </span>
      </div>
      {list.map((p) => (
        <section key={p.number}>
          <h3>Page {p.number}: {!p.left || !p.right ? 'only in one file' : p.removed.length || p.added.length ? `${plural(p.removed.length, 'word')} removed, ${p.added.length} added` : p.pictureChanged ? (p.noText ? 'looks different (scanned page, so words are not compared)' : 'same words, but the page looks different') : 'no difference'}</h3>
          <div>{[p.left, p.right].map((src, i) => (src ? <img key={i} src={src} alt={`Page ${p.number} of ${result.names[i]}`} /> : <p key={i}>No page {p.number} in this file</p>))}</div>
        </section>
      ))}
    </div>
  );
};

export default function PdfToolsPage() {
  const work = usePdfWork();
  const { docs, edits, change } = work;
  const [toolId, setToolId] = useState(null);
  const [started, setStarted] = useState(false);
  const [shared, setShared] = useState(DEFAULTS);
  const [pageAt, setPageAt] = useState({ id: null, page: 0 });
  const [busy, setBusy] = useState('');
  const [result, setResult] = useState(null);
  const [idle, setIdle] = useState(false); // just kept: show the page as it is until a setting changes
  const [search, setSearch] = useState('');
  const [dropping, setDropping] = useState(false);
  const [dialog, setDialog] = useState('');
  const [mode, setMode] = useState('choose');
  const [chosen, setChosen] = useState(null);
  const [styles, setStyles] = useState(STYLES);
  const [signatures, setSignatures] = useState([]);
  const [found, setFound] = useState({ key: null, list: [] });
  const [sheetState, setSheetState] = useState(null);
  const input = useRef(null);
  const photo = useRef(null);
  const runId = useRef(0);

  const tool = TOOLS[toolId] || TOOLS.organize;
  const usable = useMemo(() => (tool.input ? docs.filter((d) => fileMatchesAccept(d.file, tool.input.accept)) : []), [docs, tool]);
  const active = usable.find((d) => d.id === work.active) || usable[0] || null;
  const file = active?.file || null;
  const isPdf = tool.input?.accept === TOOLS.organize.input.accept;
  const opened = usePdfDocument(isPdf ? file : null);
  const pages = opened.doc?.numPages || 0;
  const page = pageAt.id === active?.id ? Math.min(pageAt.page, Math.max(0, pages - 1)) : 0;
  const shownPage = pageAt.id === active?.id ? pageAt.page : 0;
  const setPage = (n) => setPageAt({ id: active?.id, page: n });

  const optsOf = useCallback((doc) => ({ ...shared, ...Object.fromEntries(PER_FILE.map((k) => [k, DEFAULTS[k]])), ...edits[doc?.id] }), [shared, edits]);
  const p = useMemo(() => optsOf(active), [optsOf, active]);

  const fresh = () => { setResult(null); setIdle(false); };
  const set = (patch, tag) => {
    fresh();
    const own = Object.fromEntries(Object.entries(patch).filter(([k]) => PER_FILE.includes(k)));
    const rest = Object.fromEntries(Object.entries(patch).filter(([k]) => !PER_FILE.includes(k)));
    if (Object.keys(rest).length) setShared((s) => ({ ...s, ...rest }));
    if (active && Object.keys(own).length) change((w) => ({ ...w, edits: { ...w.edits, [active.id]: { ...w.edits[active.id], ...own } } }), tag || `set-${Object.keys(own).join()}`);
  };

  /* ---------- Opening files ---------- */
  const openTool = (id) => {
    runId.current += 1;
    setBusy('');
    setToolId(id);
    setStarted(true);
    setSearch('');
    setMode('choose');
    setChosen(null);
    if (id !== toolId) setShared((s) => ({ ...s, pageRange: '', password: '', password2: '' }));
    fresh();
  };
  const pick = () => input.current.click();
  const addFiles = (list, wanted = toolId) => {
    const all = Array.from(list);
    if (!all.length) return;
    let id = wanted;
    let good = TOOLS[id]?.input ? all.filter((f) => fileMatchesAccept(f, TOOLS[id].input.accept)) : [];
    if (!good.length) {
      id = toolFor(all);
      if (!id) {
        toast.error('This kind of file cannot be used here. Use a PDF, a picture, or a Word, Excel or PowerPoint file.');
        return;
      }
      good = all.filter((f) => fileMatchesAccept(f, TOOLS[id].input.accept));
      if (wanted) toast.info(`Opened in ${TOOLS[id].name}, because ${TOOLS[wanted].name} does not use this kind of file.`);
    }
    if (good.length < all.length) toast.warning(`${plural(all.length - good.length, 'file')} of another kind left out.`);
    const added = good.map((f) => ({ id: newId(), file: f }));
    if (id !== toolId) openTool(id);
    setStarted(true);
    fresh();
    setChosen(null);
    change((w) => ({ ...w, docs: [...w.docs, ...added], active: added[0].id }));
  };
  const addRef = useRef(addFiles);
  useEffect(() => { addRef.current = addFiles; });
  useEffect(() => {
    const onPaste = (e) => {
      const files = Array.from(e.clipboardData?.files || []);
      if (!files.length) return;
      e.preventDefault();
      addRef.current(files);
    };
    window.addEventListener('paste', onPaste);
    return () => window.removeEventListener('paste', onPaste);
  }, []);

  const look = (id) => {
    work.look(id);
    setChosen(null);
    fresh();
  };
  const closeFile = (id) => {
    fresh();
    change((w) => ({ ...w, docs: w.docs.filter((d) => d.id !== id) }));
  };
  const moveFile = (from, to) => {
    fresh();
    change((w) => {
      const order = usable.map((d) => d.id);
      const [id] = order.splice(from, 1);
      order.splice(to, 0, id);
      let n = 0;
      return { ...w, docs: w.docs.map((d) => (order.includes(d.id) ? w.docs.find((x) => x.id === order[n++]) : d)) };
    });
  };
  const replaceFile = (id, bytes) => change((w) => ({
    ...w,
    docs: w.docs.map((d) => (d.id === id ? { ...d, changed: true, file: new File([bytes], d.file.name, { type: PDF_TYPE }) } : d)),
    edits: { ...w.edits, [id]: undefined }
  }));

  /* ---------- What the panels need to know ---------- */
  const formInfo = useAbout(toolId === 'forms' ? file : null, readForm);
  const fields = useMemo(() => formInfo.value || [], [formInfo.value]);
  const formValues = useMemo(() => ({ ...Object.fromEntries(fields.filter((f) => f.type !== 'other').map((f) => [f.name, f.value])), ...p.form }), [fields, p.form]);
  const hidden = useAbout(toolId === 'removeHidden' ? file : null, readHidden).value;
  const sheet = sheetState?.file === file ? sheetState : null;

  const grid = tool.view === 'grid';
  const base = usePageCanvas(!grid && isPdf ? file : null, page);
  const live = useLivePreview({ on: Boolean(tool.live && !idle && opened.doc), tool: tool.id, file, page: shownPage, pages, opts: p, run: RUNNERS[tool.id] });

  const words = tool.id === 'redact' && (p.redactTerms.trim() || p.redactPatterns.length) ? JSON.stringify([p.redactTerms, p.redactPatterns]) : '';
  useEffect(() => {
    if (!words || !base) return undefined;
    let stopped = false;
    const timer = setTimeout(async () => {
      const [redactTerms, redactPatterns] = JSON.parse(words);
      const { redactMatches } = await loadTools();
      const list = await redactMatches(base.pdfPage, { redactTerms, redactPatterns });
      if (!stopped) setFound({ page: base.pdfPage, words, list });
    }, 250);
    return () => { stopped = true; clearTimeout(timer); };
  }, [words, base]);
  const marks = words && found.page === base?.pdfPage && found.words === words ? found.list : [];

  const order = useMemo(() => p.order || plainOrder(pages), [p.order, pages]);
  const parts = useMemo(() => {
    if (tool.id !== 'split' || !pages) return [];
    try {
      return splitParts(p, pages);
    } catch {
      return [];
    }
  }, [tool.id, p, pages]);

  /* ---------- Things placed on the page ---------- */
  const size = base && { width: base.width, height: base.height };
  const item = p.items.find((it) => it.id === chosen) || null;
  const setItems = (items, tag) => set({ items }, tag);
  const make = (kind, at) => {
    const common = { id: newId(), type: kind, page, on: 'page', pageW: size.width, pageH: size.height, ...styles[kind] };
    if (kind === 'text') {
      const made = fitText({ ...common, text: 'Text', fresh: true, x: at.x, y: at.y });
      return { ...made, y: clampTo(at.y - made.h / 2, made.h) };
    }
    if (kind === 'pen') return { ...common, x: at.x, y: at.y, w: 0.004, h: 0.004, points: [[0.5, 0.5]] };
    const [w, h] = [22 / size.width, 22 / size.height];
    return { ...common, x: clampTo(at.x - w / 2, w), y: clampTo(at.y - h / 2, h), w, h };
  };
  const clampTo = (v, part) => Math.max(0, Math.min(1 - part, v));
  const place = (made) => {
    setItems([...p.items, made]);
    setChosen(made.id);
    setMode('choose');
  };
  const addSignature = (canvas) => {
    if (!size) return;
    const w = Math.min(0.32, (0.14 * size.height * canvas.width) / canvas.height / size.width);
    const h = ((w * size.width) / canvas.width) * canvas.height / size.height;
    const shift = (p.items.length % 5) * 0.03;
    place({ id: newId(), type: 'image', canvas, page, on: 'page', pageW: size.width, pageH: size.height, x: clampTo(0.6 - shift, w), y: clampTo(0.78 - shift, h), w, h });
  };
  const remember = (canvas) => setSignatures((list) => [{ canvas, url: shrinkToFit(canvas, 200).toDataURL() }, ...list].slice(0, 6));
  const addPicture = async (chosenFile, clean) => {
    try {
      let canvas = shrinkToFit(await fileToCanvas(chosenFile), 2000);
      if (clean && looksLikePaper(pixelsOf(shrinkToFit(canvas, 300)))) {
        const image = cleanSignature(pixelsOf(canvas));
        const ink = inkBounds(image, 8);
        if (ink) canvas = cropCanvas(fromPixels(image), ink.x, ink.y, ink.w, ink.h);
      }
      if (clean) remember(canvas);
      addSignature(canvas);
    } catch (err) {
      toast.error(err.message);
    }
  };

  /* ---------- Running ---------- */
  const tellMe = (err) => {
    console.warn(err);
    setResult({ error: err.message || 'Something went wrong with this file.' });
  };
  const begin = (label) => {
    const id = ++runId.current;
    setBusy(label);
    setResult(null);
    return { alive: () => runId.current === id, say: (text) => { if (runId.current === id) setBusy(text); }, end: () => { if (runId.current === id) setBusy(''); } };
  };
  const pack = async (files, zipName) => {
    if (files.length === 1) return files[0];
    const { default: JSZip } = await import('jszip');
    const zip = new JSZip();
    const used = new Set();
    for (const f of files) {
      let { name } = f;
      for (let n = 2; used.has(name.toLowerCase()); n++) name = f.name.replace(/(\.[^.]+)$/, `_${n}$1`);
      used.add(name.toLowerCase());
      zip.file(name, f.bytes);
    }
    return { name: zipName || 'pdf_tools_files.zip', bytes: await zip.generateAsync({ type: 'uint8array' }), type: 'application/zip' };
  };
  const save = ({ name, bytes, type }) => saveBlob(new Blob([bytes], { type }), name);
  const deliver = async (out) => {
    const download = await pack(out.files, out.zipName);
    save(download);
    setResult({ download, message: out.message, text: out.text, warn: out.warn });
  };

  const readyOpts = async (doc, job) => {
    const o = optsOf(doc);
    if (tool.id === 'organize') return { ...o, order: o.order || plainOrder(pages) };
    if (tool.id === 'forms') return { ...o, formValues };
    if (tool.id === 'steps') return { ...o, steps: o.steps.map((s) => ({ name: TOOLS[s.tool].name, action: TOOLS[s.tool].action, opts: s.opts })) };
    if (tool.id === 'split' && o.splitMode === 'text' && !o.splitCuts.length) {
      const { cuts, names } = await (await loadTools()).findStarts(doc.file, o.splitText, job.say);
      if (!cuts.length) throw new Error(`"${o.splitText}" was not found. If this is a scan, use Make a scan searchable first.`);
      return { ...o, splitCuts: cuts, splitNames: names };
    }
    return o;
  };

  /** keep: the result takes the place of the open file instead of being downloaded. */
  const run = async (keep = false) => {
    const job = begin('Working…');
    try {
      const tools = await loadTools();
      if (tool.id === 'compare') {
        const list = await tools.comparePdfs(usable.map((d) => d.file), job.say);
        if (job.alive()) setResult({ comparison: { pages: list, names: usable.map((d) => d.file.name) } });
        return;
      }
      const act = tools[tool.action];
      const targets = tool.all ? [null] : tool.one ? [active] : usable;
      const outs = [];
      const failed = [];
      for (const [i, doc] of targets.entries()) {
        const which = targets.length > 1 ? `File ${i + 1} of ${targets.length}. ` : '';
        const say = (t) => job.say(`${which}${t}`);
        try {
          outs.push({ doc, ...(await act(doc ? [doc.file] : usable.map((d) => d.file), doc ? await readyOpts(doc, { say }) : p, say)) });
        } catch (err) {
          if (targets.length === 1) throw err;
          failed.push(`${doc.file.name}: ${err.message}`); // one failing file does not stop the others
        }
        if (!job.alive()) return;
      }
      if (!outs.length) throw new Error(failed.join(' '));
      const message = targets.length === 1 ? outs[0].message : `${outs.length} of ${targets.length} files done.${failed.length ? ` Not done: ${failed.join(' ')}` : ''}`;
      const warn = failed.length > 0 || outs.some((o) => o.warn);
      if (!keep) {
        const many = targets.length > 1;
        await deliver({ files: outs.flatMap((o) => o.files), zipName: many ? undefined : outs[0].zipName, text: outs.map((o) => o.text).filter(Boolean).join('\n\n'), message, warn });
        return;
      }
      if (tool.all || !isPdf) {
        // Pictures, Office files or several PDFs have become new PDFs, which are open now
        const made = outs.map((o) => ({ id: newId(), changed: true, file: new File([o.files[0].bytes], o.files[0].name, { type: PDF_TYPE }) }));
        const gone = new Set((tool.all ? usable : outs.map((o) => o.doc)).map((d) => d.id));
        change((w) => ({ ...w, docs: [...w.docs.filter((d) => !gone.has(d.id)), ...made], active: made[0].id }));
        setToolId(tool.id === 'scan' ? 'cleanScan' : 'organize');
      } else {
        const ready = new Map(outs.map((o) => [o.doc.id, o.files[0].bytes]));
        change((w) => ({
          ...w,
          docs: w.docs.map((d) => (ready.has(d.id) ? { ...d, changed: true, file: new File([ready.get(d.id)], d.file.name, { type: PDF_TYPE }) } : d)),
          edits: Object.fromEntries(Object.entries(w.edits).filter(([id]) => !ready.has(id)))
        }));
        if (tool.id === 'crop') setShared((s) => ({ ...s, cropTop: 0, cropBottom: 0, cropLeft: 0, cropRight: 0 }));
        setIdle(true);
      }
      setChosen(null);
      setResult({ kept: true, message, warn });
    } catch (err) {
      if (job.alive()) tellMe(err);
    } finally {
      job.end();
    }
  };
  const side = async (label, work2) => {
    const job = begin(label);
    try {
      const out = await work2(await loadTools(), job);
      if (out?.files && job.alive()) await deliver(out);
    } catch (err) {
      if (job.alive()) tellMe(err);
    } finally {
      job.end();
    }
  };
  const downloadOpen = () => {
    const list = usable.filter((d) => d.changed);
    side('Preparing…', async () => ({
      files: await Promise.all((list.length ? list : usable).map(async (d) => ({ name: `${baseName(d.file.name)}_edited.pdf`, bytes: new Uint8Array(await d.file.arrayBuffer()), type: PDF_TYPE }))),
      zipName: 'edited_pdfs.zip', message: ''
    }));
  };

  /* ---------- Undo and keys ---------- */
  const stepBack = (which) => {
    work[which]();
    setChosen(null);
    setResult(null);
    setIdle(Boolean(tool.live)); // show the file itself, not the same change put on again
  };
  const keys = useRef(null);
  useEffect(() => { keys.current = { stepBack, busy }; });
  useEffect(() => {
    const onKey = (e) => {
      if (e.key === 'Escape') {
        setMode('choose');
        setChosen(null);
      }
      if (!(e.metaKey || e.ctrlKey) || e.key.toLowerCase() !== 'z' || e.target.matches?.('input:not([type="checkbox"]):not([type="range"]), textarea')) return;
      e.preventDefault();
      if (!keys.current.busy) keys.current.stepBack(e.shiftKey ? 'redo' : 'undo');
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, []);

  /* ---------- Why the button is not ready ---------- */
  const least = tool.least ?? 1;
  const targetsOpen = tool.view !== 'page' || opened.doc || ['repair', 'unlock'].includes(tool.id) || usable.length > 1;
  const blocked =
    usable.length < least ? (least === 2 ? 'Add two files first' : 'Add a file first')
      : tool.most && usable.length > tool.most ? 'Keep only two files'
        : isPdf && opened.locked && tool.id !== 'unlock' && tool.view !== 'board' && usable.length === 1 ? 'Open the file with its password first'
        : isPdf && !targetsOpen ? (opened.loading ? 'Opening the file' : 'This file cannot be opened')
          : tool.view === 'grid' && !pages ? 'Opening the file'
            : ['edit', 'sign'].includes(tool.id) && !p.items.length ? 'Put something on a page first'
              : tool.id === 'redact' && !p.redactBoxes.length && !words ? 'Draw a box or type some words'
                : tool.id === 'deletePages' && !p.removePages.trim() ? 'Click the pages to remove'
                  : tool.id === 'protect' && (!p.password || p.password !== p.password2) ? 'Type the password twice'
                    : tool.id === 'forms' && !fields.length ? 'No form boxes in this file'
                      : tool.id === 'watermark' && p.wmKind === 'image' && !p.wmImage ? 'Choose the picture'
                        : tool.id === 'steps' && !p.steps.length ? 'Add a step'
                          : tool.id === 'steps' && p.steps.some((s) => s.tool === 'protect' && (!s.opts.password || s.opts.password !== s.opts.password2)) ? 'Open the step Lock with a password and type the password twice'
                          : tool.id === 'split' && p.splitMode === 'cuts' && !p.splitCuts.length ? 'Click where to cut' : '';
  const canSplit = tool.id !== 'split' || parts.length > 0 || (p.splitMode === 'text' && !p.splitCuts.length);

  const camera = tool.id === 'scan' ? <button type="button" className="secondary" onClick={() => setDialog('camera')}><Camera size={15} /> Use the camera</button> : null;
  const findBlanks = () => side('Looking for blank pages…', async (tools, job) => {
    const blank = await tools.findBlankPages(file, job.say);
    if (!job.alive()) return;
    if (!blank.length) toast.info('No blank pages were found.');
    else if (tool.id === 'organize') {
      const left = order.filter((o) => o.file || o.blank || !blank.includes(o.index));
      if (!left.length) throw new Error('Every page looks blank, so none was removed.');
      set({ order: left });
      toast.success(`${plural(order.length - left.length, 'blank page')} removed. Undo brings ${order.length - left.length === 1 ? 'it' : 'them'} back.`);
    } else {
      set({ removePages: [...new Set([...pagesOrNone(p.removePages || '0', pages), ...blank])].sort((a, b) => a - b).map((n) => n + 1).join(', ') });
      toast.info(`${plural(blank.length, 'blank page')} marked. Check them before you save.`);
    }
  });

  const ctx = {
    count: usable.length, busy: Boolean(busy), page, mode, item, signatures, found: marks.length, hidden, camera,
    style: styles[mode] || {},
    setStyle: (patch) => setStyles((s) => ({ ...s, [mode]: { ...s[mode], ...patch } })),
    setMode: (m) => { setMode(m); setChosen(null); },
    changeItem: (id, patch, tag) => {
      const before = p.items.find((it) => it.id === id);
      const next = { ...before, ...patch, fresh: false };
      setItems(p.items.map((it) => (it.id === id ? (next.type === 'text' ? fitText(next) : next) : it)), tag && `${tag}-${id}`);
      const look2 = Object.fromEntries(Object.entries(patch).filter(([k]) => ['color', 'size', 'thick', 'bold'].includes(k)));
      if (Object.keys(look2).length) setStyles((s) => ({ ...s, [before.type]: { ...s[before.type], ...look2 } }));
    },
    removeItem: (id) => { setItems(p.items.filter((it) => it.id !== id)); setChosen(null); },
    addPicture, addSignature,
    addText: (text) => { if (size) place(fitText({ ...make('text', { x: 0.62, y: 0.87 + (p.items.length % 3) * 0.035 }), text, fresh: text === 'Name' })); },
    openStudio: () => setDialog('signature'),
    blankButton: <button type="button" className="secondary" disabled={!pages || Boolean(busy)} onClick={findBlanks}><Search size={14} /> {tool.id === 'organize' ? 'Remove blank pages' : 'Find blank pages'}</button>,
    findStarts: () => side('Looking…', async (tools, job) => {
      const { cuts, names } = await tools.findStarts(file, p.splitText, job.say);
      if (!job.alive()) return;
      if (!cuts.length) throw new Error(`"${p.splitText}" was not found. If this is a scan, use Make a scan searchable first.`);
      set({ splitCuts: cuts, splitNames: names });
    }),
    exportForm: () => side('Working…', (tools) => tools.exportForm([file], { formValues })),
    form: {
      fields, values: formValues, loading: Boolean(file) && !formInfo.file && !formInfo.failed, sheet,
      setValue: (name, value) => set({ form: { ...p.form, [name]: value } }, `form-${name}`),
      setSheet: setSheetState,
      readSheet: async (excel) => {
        try {
          const [XLSX, { readWorkbook }, { matchColumns }] = await Promise.all([import('xlsx'), import('../utils/readWorkbook.js'), loadTools()]);
          const book = readWorkbook(await excel.arrayBuffer(), { cellDates: true });
          const rows = XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { raw: false, defval: '' });
          if (!rows.length) throw new Error('The first sheet of this file has no rows.');
          const headers = Object.keys(rows[0]);
          setSheetState({ file, name: excel.name, rows, headers, columns: matchColumns(fields, headers), nameColumn: headers[0] });
        } catch (err) {
          toast.error(err.message);
        }
      },
      fillAll: () => side('Filling…', (tools, job) => tools.fillMany([file], { formRows: sheet.rows, formColumns: sheet.columns, formNameColumn: sheet.nameColumn, formValues, formFields: fields, formFlatten: p.formFlatten }, job.say))
    }
  };

  /* ---------- The middle of the page ---------- */
  const middle = () => {
    if (result?.comparison) {
      return <Comparison result={result.comparison} onClose={() => setResult(null)} onSave={async () => save((await loadTools()).compareReport(result.comparison.pages, result.comparison.names).files[0])} />;
    }
    if (result?.text) {
      return (
        <div className="pt-text">
          <div className="pt-gridbar"><strong>Text from {usable.length > 1 ? plural(usable.length, 'file') : file.name}</strong><span className="pt-gridbar__end"><button type="button" className="secondary" onClick={() => navigator.clipboard.writeText(result.text).then(() => toast.success('Text copied'), () => toast.error('The browser blocked copying'))}><Copy size={14} /> Copy all</button><button type="button" className="secondary" onClick={() => setResult(null)}>Back to the page</button></span></div>
          <pre>{result.text}</pre>
        </div>
      );
    }
    if (tool.view === 'html') return <iframe className="pt-html" title="How the HTML looks" sandbox="" srcDoc={p.htmlCode} />;
    if (!usable.length) {
      return (
        <div className="it-stage is-empty">
          <div className="pt-empty">
            <button type="button" onClick={pick}><FileUp size={16} /> Choose {tool.least === 2 ? 'two or more' : ''} {tool.input.label}</button>
            {camera}
            <p>or drop them anywhere on this page</p>
          </div>
        </div>
      );
    }
    if (tool.view === 'board') return <FileBoard docs={usable} onMove={tool.all ? moveFile : undefined} onRemove={closeFile} onAdd={tool.most && usable.length >= tool.most ? undefined : pick} addLabel="Add more" />;
    if (opened.locked && tool.id !== 'unlock') return <LockedCard key={active.id} file={file} onOpen={(bytes) => { replaceFile(active.id, bytes); toast.success('Opened.'); }} />;
    if (opened.error) {
      return (
        <div className="it-stage is-empty"><div className="pt-empty">
          <TriangleAlert size={26} />
          <p>{opened.locked ? `${file.name} is locked. Type its password on the right, then download.` : opened.error}</p>
          {!opened.locked && tool.id !== 'repair' && <button type="button" onClick={() => openTool('repair')}>Open Repair PDF</button>}
        </div></div>
      );
    }
    if (grid) {
      if (!pages) return null;
      if (tool.id === 'organize') return <OrganizeGrid key={active.id} file={file} order={order} busy={Boolean(busy)} onOrder={(next) => set({ order: next })} onError={(m) => toast.warning(m)} onSaveSome={(list) => side('Saving…', (tools) => tools.organize([file], { order: list }).then((o) => ({ ...o, files: [{ ...o.files[0], name: `${baseName(file.name)}_selected.pdf` }], message: `Saved ${plural(list.length, 'page')}.` })))} />;
      if (tool.id === 'deletePages') {
        const gone = p.removePages.trim() ? pagesOrNone(p.removePages, pages) : [];
        return <RemoveGrid file={file} pages={pages} marked={gone} onToggle={(i) => set({ removePages: (gone.includes(i) ? gone.filter((n) => n !== i) : [...gone, i]).sort((a, b) => a - b).map((n) => n + 1).join(', ') })} />;
      }
      const cut = p.splitMode === 'cuts' || p.splitMode === 'text';
      return <SplitGrid file={file} pages={pages} parts={parts} onCut={cut ? (i) => set({ splitCuts: p.splitCuts.includes(i) ? p.splitCuts.filter((c) => c !== i) : [...p.splitCuts, i] }) : undefined} />;
    }
    const layers = base && !busy && (
      tool.id === 'edit' || tool.id === 'sign' ? <ItemsLayer items={p.items} page={page} pages={pages} size={size} mode={mode} make={make} chosen={chosen} onChoose={setChosen} onItems={setItems} onMade={(made) => { setChosen(made.id); setMode('choose'); }} />
        : tool.id === 'redact' ? <RedactLayer boxes={p.redactBoxes} found={marks} page={page} onBoxes={(redactBoxes, tag) => set({ redactBoxes }, tag)} />
          : tool.id === 'crop' ? <CropLayer margins={[p.cropTop, p.cropBottom, p.cropLeft, p.cropRight]} size={size} onMargins={([cropTop, cropBottom, cropLeft, cropRight]) => set({ cropTop, cropBottom, cropLeft, cropRight })} />
            : tool.id === 'forms' ? <FormLayer pdfPage={base.pdfPage} fields={fields} values={formValues} onValue={ctx.form.setValue} /> : null
    );
    const total = live.pages || pages;
    return (
      <PdfPagePreview
        page={Math.min(shownPage, Math.max(0, total - 1))} pages={total} onPage={(n) => { setPage(n); setChosen(null); }}
        canvas={live.canvas || base?.canvas} label={`Page ${page + 1} of ${file.name}`} hint={live.note || HINTS[tool.id] || (tool.live && !idle && live.canvas ? 'This is how the page will look' : '')}
      >
        {layers}
      </PdfPagePreview>
    );
  };

  /* ---------- The page ---------- */
  const Panel = PANELS[tool.id];
  const showStart = !docs.length && !started;
  const matches = (t) => !search.trim() || `${t.name} ${t.hint} ${t.short}`.toLowerCase().includes(search.trim().toLowerCase());
  const groups = TOOL_GROUPS.map((g) => ({ ...g, tools: g.tools.filter(matches) })).filter((g) => g.tools.length);
  const chooseTool = (id) => {
    openTool(id);
    if (!TOOLS[id].input) return;
    if (!docs.some((d) => fileMatchesAccept(d.file, TOOLS[id].input.accept))) {
      input.current.accept = TOOLS[id].input.accept;
      pick();
    }
  };
  const finder = (
    <div className="pt-find">
      <Search size={14} />
      <input type="search" placeholder={`Search ${TOOL_COUNT} tools`} aria-label="Search PDF tools" value={search} onChange={(e) => setSearch(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter' && search.trim() && groups.length) (showStart ? chooseTool : openTool)(groups[0].tools[0].id); }} />
    </div>
  );
  const several = !tool.one && !tool.all && usable.length > 1;
  const changedFile = active?.changed;
  const MainIcon = ['compare', 'pdf2text'].includes(tool.id) ? tool.icon : Download;

  return (
    <div
      className="image-tools pdf-tools"
      onDragOver={(e) => {
        if (!Array.from(e.dataTransfer.types).includes('Files')) return;
        e.preventDefault();
        setDropping(true);
      }}
      onDragLeave={(e) => { if (!e.currentTarget.contains(e.relatedTarget)) setDropping(false); }}
      onDrop={(e) => {
        if (!e.dataTransfer.files.length) return;
        e.preventDefault();
        setDropping(false);
        addFiles(e.dataTransfer.files);
      }}
    >
      <input ref={input} type="file" hidden multiple data-no-drop data-testid="pdf-files" accept={toolId && tool.input ? tool.input.accept : ANY} aria-label="Choose files" onChange={(e) => { const list = Array.from(e.target.files); e.target.value = ''; addFiles(list); }} />
      <input ref={photo} type="file" hidden data-no-drop accept="image/*" aria-label="Photo of a signature" onChange={(e) => { const [f] = e.target.files; e.target.value = ''; if (f) { setDialog(''); addPicture(f, true); } }} />
      <ToolTopBar
        title="PDF Tools"
        icon={FileText}
        compact
        maxWidth={null}
        actions={!showStart && (
          <>
            <button type="button" className="secondary it-head" disabled={!work.canUndo || Boolean(busy)} onClick={() => stepBack('undo')} title="Undo (Ctrl or ⌘ Z)"><Undo2 size={15} /><span>Undo</span></button>
            <button type="button" className="secondary it-head" disabled={!work.canRedo || Boolean(busy)} onClick={() => stepBack('redo')} title="Redo (Shift and Ctrl or ⌘ Z)" aria-label="Redo"><Redo2 size={15} /></button>
            {tool.input && <button type="button" className="secondary it-head" onClick={pick}><FilePlus2 size={15} /><span>Add files</span></button>}
          </>
        )}
      />

      {showStart ? (
        <main className="it-start">
          <button type="button" className="it-drop" onClick={pick}>
            <FileUp size={34} />
            <strong>Drop files here, or click to choose</strong>
            <span>PDF, pictures, Word, Excel or PowerPoint, one or many</span>
          </button>
          <p className="it-private">Your files stay on this computer. Nothing is uploaded.</p>
          <h2>What do you want to do?</h2>
          <div className="it-goals">
            {GOALS.map((g) => {
              const Icon = TOOLS[g.tool].icon;
              return <button key={g.title} type="button" onClick={() => { if (g.tool === 'split') setShared((s) => ({ ...s, splitMode: 'text' })); chooseTool(g.tool); }}><Icon size={20} /><span><strong>{g.title}</strong><small>{g.text}</small></span></button>;
            })}
          </div>
          <div className="pt-all"><h2>All tools</h2>{finder}</div>
          {groups.map((g) => (
            <section key={g.name} className="pt-all__group">
              <h3>{g.name}</h3>
              <div>{g.tools.map((t) => { const Icon = t.icon; return <button key={t.id} type="button" title={t.hint} onClick={() => chooseTool(t.id)}><Icon size={16} />{t.name}</button>; })}</div>
            </section>
          ))}
          {!groups.length && <p className="it-private">No tool matches that search.</p>}
        </main>
      ) : (
        <div className="it-work">
          <nav className="it-tools" aria-label="PDF tools">
            {finder}
            {groups.map((g) => (
              <div key={g.name}>
                <h3>{g.name}</h3>
                {g.tools.map((t) => {
                  const Icon = t.icon;
                  return <button key={t.id} type="button" aria-current={t.id === tool.id ? 'page' : undefined} disabled={Boolean(busy)} title={`${t.name}. ${t.hint}`} onClick={() => openTool(t.id)}><Icon size={16} /><span className="it-tools__long">{t.name}</span><span className="it-tools__short">{t.short}</span></button>;
                })}
              </div>
            ))}
            {!groups.length && <p className="pt-hint">No tool matches that search.</p>}
          </nav>

          <main className="it-main">
            {middle()}
            {(busy || live.working || (isPdf && opened.loading)) && <div className="it-busy" role="status"><i className="spin" />{busy || (opened.loading ? 'Opening the file…' : 'Working…')}{busy && <button type="button" className="it-link" onClick={() => { runId.current += 1; setBusy(''); }}>Stop</button>}</div>}
            {live.problem && !busy && !live.working && <div className="it-problem" role="alert"><TriangleAlert size={16} />{live.note}</div>}
            {tool.view !== 'board' && usable.length > 1 && !result?.comparison && (
              <div className="it-strip pt-strip" aria-label="Open files">
                {usable.map((d) => (
                  <div key={d.id} className={d.id === active?.id ? 'is-on' : ''}>
                    <button type="button" title={d.file.name} aria-label={`Open ${d.file.name}`} aria-pressed={d.id === active?.id} onClick={() => look(d.id)}><FileFace file={d.file} />{d.changed && <i title="Changed" />}</button>
                    <button type="button" className="it-strip__close" aria-label={`Close ${d.file.name}`} onClick={() => closeFile(d.id)}><X size={11} /></button>
                    <small>{d.file.name}</small>
                  </div>
                ))}
              </div>
            )}
          </main>

          <aside className="it-panel" aria-label={`${tool.name} settings`}>
            <div className="it-panel__body">
              <div><h2>{tool.name}</h2><p>{tool.hint}</p></div>
              {(usable.length > 0 || !tool.input || tool.id === 'steps') && <Panel key={`${tool.id}-${tool.one ? active?.id : ''}`} p={p} set={set} ctx={ctx} />}
            </div>
            <div className="it-panel__foot">
              {result && !result.comparison && (
                <div className={`it-size ${result.error || result.warn ? 'is-bad' : 'is-good'}`} role={result.error ? 'alert' : 'status'}>
                  {result.error || result.warn ? <TriangleAlert size={18} /> : <CheckCircle2 size={18} />}
                  <div className="pt-result">
                    {result.download && <><strong>{result.download.name}</strong> <span>{sizeText(result.download.bytes.length)}</span></>}
                    {result.kept && <strong>Kept. You can go on with another tool.</strong>}
                    <small>{result.error || result.message}</small>
                    {result.download && <button type="button" className="it-link" onClick={() => save(result.download)}>Download again</button>}
                  </div>
                </div>
              )}
              {idle ? <button type="button" disabled={Boolean(busy)} onClick={downloadOpen}><Download size={15} /> Download PDF</button> : (
                <>
                  <button type="button" disabled={Boolean(blocked) || !canSplit || Boolean(busy)} onClick={() => run()}><MainIcon size={15} /> {several ? `${tool.verb} (${usable.length} files)` : tool.id === 'split' && parts.length > 1 ? `Download ${parts.length} files` : tool.verb}</button>
                  {tool.keep && <button type="button" className="secondary" disabled={Boolean(blocked) || Boolean(busy)} title="Use the result with another tool. Undo takes it back." onClick={() => run(true)}>Keep working on it</button>}
                  {changedFile && isPdf && <button type="button" className="secondary" disabled={Boolean(busy)} onClick={downloadOpen}>Download without this step</button>}
                  {blocked && usable.length > 0 && <small className="pt-hint">{blocked}.</small>}
                </>
              )}
            </div>
          </aside>
        </div>
      )}

      {dialog === 'camera' && (
        <Dialog title="Photograph the pages" wide onClose={() => setDialog('')} footer={<button type="button" className="ui-btn ui-btn--primary" onClick={() => setDialog('')}>Done{usable.length ? `, ${plural(usable.length, 'page')}` : ''}</button>}>
          <ScanCamera count={usable.length} onCapture={(shot) => addFiles([shot], 'scan')} />
        </Dialog>
      )}
      {dialog === 'signature' && (
        <Dialog title="Make a signature" wide onClose={() => setDialog('')}>
          <div className="pt-studio"><SignatureStudio useLabel="Put it on the page" onPhoto={() => photo.current.click()} onUse={(canvas) => { remember(canvas); addSignature(canvas); setDialog(''); }} /></div>
        </Dialog>
      )}
      {dropping && <div className="it-dropping">Drop to open</div>}
    </div>
  );
}
