import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Camera, CheckCircle2, Copy, Download, EyeOff, FileCheck2, FileDown, Files, ImagePlus, Images, Minus, PenLine, Plus, Printer, Redo2,
  RotateCcw, Scissors, Sparkles, SplitSquareHorizontal, TriangleAlert, Undo2, X
} from 'lucide-react';
import ToolTopBar from '../components/ToolTopBar';
import ScanCamera from '../components/pdf/ScanCamera';
import { toast } from '../components/ui/feedback';
import usePictures from '../components/image/usePictures';
import SignatureStudio from '../components/image/SignatureStudio';
import Stage, { Box, Corners, Surface, boxBetween } from '../components/image/Stage';
import { PANELS } from '../components/image/panels';
import { DEFAULTS, FOR_ALL, PER_PICTURE, SHOWS_AT_ONCE, TOOL_GROUPS, TOOLS } from '../components/image/tools';
import { clamp, context, fileToCanvas, hasTransparency, loadImage, makeCanvas, shrinkToFit, tooLarge } from '../utils/image/canvas';
import { encodeCanvas, extensionOf, saveBlob, sizeText } from '../utils/image/encode';
import { loadOwnPresets, PAPERS, saveOwnPresets } from '../utils/image/presets';
import { printTiles, renderCombine, renderers, renderForm, renderSheet, stampOf } from '../utils/image/render';
import '../styles/image-tools.css';

const PREVIEW_SIDE = 1600;
const isPicture = (f) => f.type.startsWith('image/') || /\.(svg|hei[cf])$/i.test(f.name);
const baseName = (name) => name.replace(/\.[^/.]+$/, '');
const fresh = (tool) => ({ ...DEFAULTS[tool], ...PER_PICTURE[tool] });

const GOALS = [
  { tool: 'form', icon: FileCheck2, title: 'Photo for a form', text: 'Exact size and KB, face in place' },
  { tool: 'form', kind: 'signature', icon: FileDown, title: 'Signature for a form', text: 'Clean white paper, right size' },
  { tool: 'sign', icon: PenLine, title: 'Make a signature', text: 'Draw, type or photograph it' },
  { tool: 'background', icon: Scissors, title: 'Remove a background', text: 'People, ink on paper, or one colour' },
  { tool: 'form', many: true, icon: Files, title: 'Many photos at once', text: 'A whole class, saved as one ZIP' },
  { tool: 'sheet', icon: Printer, title: 'Print passport photos', text: 'Laid out on A4 or photo paper' },
  { tool: 'hide', icon: EyeOff, title: 'Hide private details', text: 'Numbers, signatures and faces' },
  { tool: 'save', icon: FileDown, title: 'Make a file smaller', text: 'Get under a KB limit' }
];

/** The picture being placed, drawn inside its box. */
const StampView = ({ image, opacity, angle }) => {
  const ref = useRef(null);
  useEffect(() => {
    const small = shrinkToFit(image, 900);
    ref.current.width = small.width;
    ref.current.height = small.height;
    context(ref.current).drawImage(small, 0, 0);
  }, [image]);
  return <canvas ref={ref} style={{ opacity: opacity / 100, transform: `rotate(${angle}deg)` }} aria-hidden="true" />;
};

const Dialog = ({ title, onClose, children, footer, wide }) => {
  const box = useRef(null);
  useEffect(() => {
    const before = document.activeElement;
    box.current.focus();
    const onKey = (e) => { if (e.key === 'Escape') onClose(); };
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('keydown', onKey);
      before?.focus?.();
    };
  }, [onClose]);
  return (
    <div className="ui-modal-overlay" onMouseDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div ref={box} tabIndex={-1} className={`ui-modal ${wide ? '' : 'ui-modal--md'}`} role="dialog" aria-modal="true" aria-label={title}>
        <div className="it-dialog__head"><h2>{title}</h2><button type="button" className="ui-icon-btn" aria-label="Close" onClick={onClose}><X size={16} /></button></div>
        <div className="it-dialog__body">{children}</div>
        {footer && <div className="ui-modal__footer">{footer}</div>}
      </div>
    </div>
  );
};

export default function ImageToolsPage() {
  const showError = useCallback((message) => toast.error(message), []);
  const pictures = usePictures(showError);
  const { docs, active } = pictures;
  const [tool, setTool] = useState('form');
  const [started, setStarted] = useState(false);
  const [settings, setSettings] = useState(DEFAULTS);
  const [touched, setTouched] = useState(false);
  const [idle, setIdle] = useState(false); // just applied: show the picture as it is until a setting changes
  const [preview, setPreview] = useState(null);
  const [file, setFile] = useState(null);
  const [busy, setBusy] = useState('');
  const [thinking, setThinking] = useState(false);
  const [zoom, setZoom] = useState(1);
  const [comparing, setComparing] = useState(false);
  const [camera, setCamera] = useState(false);
  const [batch, setBatch] = useState(null);
  const [dropping, setDropping] = useState(false);
  const [brushAt, setBrushAt] = useState(null);
  const [drawing, setDrawing] = useState(false);
  const [ownPresets, setOwnPresets] = useState(loadOwnPresets);
  const [tiles, setTiles] = useState(null);
  const input = useRef(null);
  const stopBatch = useRef(false);

  const p = settings[tool];
  const source = active?.canvas || null;
  const small = useMemo(() => (source ? shrinkToFit(source, PREVIEW_SIDE) : null), [source]);
  const frame = active?.frames[settings.form.kind] || null;
  const edits = Boolean(renderers[tool]);

  const set = useCallback((patch) => {
    setSettings((all) => ({ ...all, [tool]: { ...all[tool], ...patch } }));
    setTouched(true);
    setIdle(false);
    if (tool === 'form' && ['w', 'h', 'kind', 'clean'].some((k) => k in patch)) pictures.clearFrames();
  }, [tool, pictures]);

  const resetPicture = (id) => setSettings((all) => (PER_PICTURE[id] ? { ...all, [id]: { ...all[id], ...PER_PICTURE[id] } } : all));

  /* ---------- Placing another picture ---------- */
  const place = settings.place;
  const stamp = useMemo(() => stampOf(place), [place]);
  const placeBox = useMemo(() => {
    if (place.box || !stamp || !source) return place.box;
    const w = Math.min(0.35, (0.4 * source.height * stamp.width) / stamp.height / source.width);
    const h = ((w * source.width) / stamp.width) * stamp.height / source.height;
    return { x: 0.94 - w, y: 0.94 - h, w, h };
  }, [place.box, stamp, source]);

  /* ---------- Live preview ---------- */
  useEffect(() => {
    if (!small || !source) {
      setPreview(null);
      return undefined;
    }
    let stopped = false;
    const plain = { canvas: small, info: {}, from: source, tool };
    if (idle || (!edits && tool !== 'form')) {
      setPreview(plain);
      return undefined;
    }
    const wait = setTimeout(() => { if (!stopped) setThinking(true); }, 180);
    const timer = setTimeout(async () => {
      try {
        const result = tool === 'form'
          ? await renderForm(small, { ...p, w: Number(p.w) || 1, h: Number(p.h) || 1, stripName: p.nameFromFile ? baseName(active.name) : p.stripName }, { frame })
          : await renderers[tool](small, p, { preview: true, full: source });
        if (!stopped) setPreview({ ...result, from: source, tool });
      } catch (err) {
        if (!stopped) setPreview({ ...plain, error: err.message });
      } finally {
        clearTimeout(wait);
        if (!stopped) setThinking(false);
      }
    }, 0);
    return () => {
      stopped = true;
      clearTimeout(timer);
      clearTimeout(wait);
    };
  }, [small, source, tool, p, frame, idle, edits, active?.name]);

  const shown = preview?.from === source && preview?.tool === tool ? preview : null;

  /* ---------- Size of the finished file ---------- */
  const formOptions = (f) => ({ type: 'image/jpeg', quality: 0.95, minKB: Number(f.min) || 0, maxKB: Number(f.max) || 0, dpi: f.dpi });
  const saveOptions = (s) => (s.way === 'kb'
    ? { type: s.type, maxKB: Number(s.maxKB) || 1, mayShrink: s.mayShrink, background: s.background }
    : { type: s.type, quality: s.quality / 100, background: s.background });

  useEffect(() => {
    if (!shown || shown.error || (tool !== 'form' && tool !== 'save')) {
      setFile(null);
      return undefined;
    }
    let stopped = false;
    const timer = setTimeout(() => {
      encodeCanvas(tool === 'form' ? shown.canvas : source, tool === 'form' ? formOptions(p) : saveOptions(p))
        .then((result) => { if (!stopped) setFile(result); })
        .catch((err) => { if (!stopped) { setFile(null); toast.error(err.message); } });
    }, tool === 'form' ? 120 : 300);
    return () => {
      stopped = true;
      clearTimeout(timer);
    };
  }, [shown, tool, p, source]);

  const seeThrough = useMemo(() => Boolean(tool === 'save' && source && hasTransparency(source)), [tool, source]);

  /* ---------- Sheets and joined pictures ---------- */
  const sheet = settings.sheet;
  const sheetDocs = useMemo(() => (sheet.all ? docs : active ? [active] : []), [sheet.all, docs, active]);
  const sheetKey = tool === 'sheet' ? JSON.stringify([sheetDocs.map((d) => [d.id, d.undo.length, d.redo.length]), sheet.w, sheet.h]) : '';
  const joinKey = tool === 'combine' ? JSON.stringify(docs.map((d) => [d.id, d.undo.length, d.redo.length])) : '';
  const manyKey = sheetKey || joinKey;
  const needed = useRef({});
  useEffect(() => { needed.current = { sheetDocs, docs, canvasOf: pictures.canvasOf }; });
  useEffect(() => {
    if (!manyKey) return undefined;
    let stopped = false;
    const load = async () => {
      setThinking(true);
      const made = [];
      try {
        for (const doc of sheetKey ? needed.current.sheetDocs : needed.current.docs) {
          const canvas = await needed.current.canvasOf(doc);
          if (stopped) return;
          made.push(sheetKey ? (await printTiles([shrinkToFit(canvas, 2400)], { w: Number(sheet.w) || 35, h: Number(sheet.h) || 45 }))[0] : shrinkToFit(canvas, 3000));
        }
        if (!stopped) setTiles({ key: manyKey, list: made });
      } catch (err) {
        if (!stopped) toast.error(err.message);
      } finally {
        if (!stopped) setThinking(false);
      }
    };
    load();
    return () => { stopped = true; };
  }, [manyKey, sheetKey, sheet.w, sheet.h]);

  const ready = tiles?.key === manyKey && tiles?.list.length ? tiles.list : null;
  const sheetPlan = useMemo(() => {
    const copies = sheet.fill ? 0 : Math.max(1, Number(sheet.count) || 1) * (sheet.all ? sheetDocs.length : 1);
    return { paper: PAPERS.find((x) => x.id === sheet.paper), w: Number(sheet.w) || 35, h: Number(sheet.h) || 45, gap: sheet.gap, margin: sheet.margin, count: copies, lines: sheet.lines };
  }, [sheet, sheetDocs.length]);
  const sheetView = useMemo(() => (tool === 'sheet' && ready ? renderSheet(ready, sheetPlan, { onlyPage: 0 }) : null), [tool, ready, sheetPlan]);
  const joined = useMemo(() => (tool === 'combine' && ready ? renderCombine(ready, settings.combine, { side: PREVIEW_SIDE }) : null), [tool, ready, settings.combine]);

  /* ---------- Applying ---------- */
  const shows = edits && !idle && (touched || SHOWS_AT_ONCE.includes(tool)) && !shown?.error;
  const canApply = shows && !(tool === 'hide' && !p.areas.length) && !(tool === 'place' && !p.image) && !(tool === 'caption' && !p.top.trim() && !p.bottom.trim());

  const finished = async () => (await renderers[tool](source, tool === 'place' ? { ...p, box: placeBox } : p, { full: source })).canvas;

  const run = async (label, job) => {
    if (busy) return undefined;
    setBusy(label);
    await new Promise((resolve) => { setTimeout(resolve, 30); }); // lets the message appear before heavy work
    try {
      return await job();
    } catch (err) {
      toast.error(err.message || 'Something went wrong. Try again.');
      return undefined;
    } finally {
      setBusy('');
    }
  };

  const apply = () => run('Applying…', async () => {
    const canvas = await finished();
    pictures.commit(active.id, canvas);
    resetPicture(tool);
    setTouched(false);
    setIdle(true);
    return true;
  });

  /** Changes that were started are kept when moving on. Undo takes them back. */
  const settle = async () => {
    if (!touched || !canApply || !source) return;
    if (await apply()) toast.info(`${TOOLS[tool].name}: your changes were kept. Use Undo to take them back.`);
  };

  const openTool = async (id, patch) => {
    if (id !== tool) await settle();
    resetPicture(id);
    if (patch) setSettings((all) => ({ ...all, [id]: { ...all[id], ...patch } }));
    setTool(id);
    setTouched(Boolean(patch?.image)); // a signature just made is kept, like any other change
    setIdle(false);
    setStarted(true);
    setZoom(1);
  };

  const openPicture = async (id) => {
    if (id === active?.id) return;
    await settle();
    resetPicture(tool);
    setTouched(false);
    setIdle(false);
    setZoom(1);
    pictures.select(id);
  };

  /* ---------- Opening ---------- */
  const addFiles = async (list) => {
    const chosen = Array.from(list).filter(isPicture);
    if (!chosen.length) {
      if (list.length) toast.error('That is not a picture. Use PNG, JPG, WebP or SVG.');
      return;
    }
    await settle();
    resetPicture(tool);
    setTouched(false);
    setIdle(false);
    setZoom(1);
    setStarted(true);
    if (tool === 'sign' || tool === 'html') setTool('form');
    pictures.addFiles(chosen);
    if (chosen.length < list.length) toast.warning(`${list.length - chosen.length} files are not pictures and were left out.`);
  };
  const addRef = useRef(addFiles);
  useEffect(() => { addRef.current = addFiles; });

  useEffect(() => {
    const onPaste = (e) => {
      const files = Array.from(e.clipboardData?.files || []).filter(isPicture);
      if (!files.length) return;
      e.preventDefault();
      addRef.current(files);
    };
    window.addEventListener('paste', onPaste);
    return () => window.removeEventListener('paste', onPaste);
  }, []);

  const startGoal = (goal) => {
    const photo = { preset: 'photo-small', kind: 'photo', w: 200, h: 230, min: 20, max: 50, dpi: 0 };
    const signature = { preset: 'sign-small', kind: 'signature', w: 140, h: 60, min: 10, max: 20, dpi: 0 };
    openTool(goal.tool, goal.tool === 'form' ? (goal.kind ? signature : photo) : null);
    if (goal.tool === 'sign') return;
    setStarted(false);
    input.current.click();
  };

  /* ---------- Undo and keys ---------- */
  const stepBack = (which) => {
    if (!active?.[which].length) return;
    pictures[which](active.id);
    resetPicture(tool);
    setTouched(false);
    setIdle(true);
  };
  const startOver = () => {
    pictures.commit(active.id, active.original);
    setSettings((all) => ({ ...all, [tool]: fresh(tool) }));
    setTouched(false);
    setIdle(true);
  };
  const keys = useRef(null);
  useEffect(() => { keys.current = stepBack; });
  useEffect(() => {
    const onKey = (e) => {
      if (!(e.metaKey || e.ctrlKey) || e.key.toLowerCase() !== 'z' || e.target.matches?.('input[type="text"], input[type="number"], textarea')) return;
      e.preventDefault();
      keys.current(e.shiftKey ? 'redo' : 'undo');
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, []);

  /* ---------- Saving ---------- */
  const said = (name, blob, note) => toast.success(`${name} (${sizeText(blob.size)}) downloaded.${note ? ` ${note}.` : ''}`);

  const formCanvas = (canvas, doc, all) => renderForm(canvas, { ...p, w: Number(p.w) || 1, h: Number(p.h) || 1, batch: all, stripName: p.nameFromFile ? baseName(doc.name) : p.stripName }, { frame: doc.frames[p.kind] || null });

  /** See-through pictures become PNG; photos stay JPG. */
  const plainOptions = (canvas, doc) => (hasTransparency(canvas) || (doc.type !== 'image/jpeg' && doc.type !== 'image/webp' && !/hei/.test(doc.type)) ? { type: 'image/png' } : { type: 'image/jpeg', quality: 0.93 });

  const download = () => run('Preparing the file…', async () => {
    let result;
    let name = baseName(active.name);
    if (tool === 'form') {
      const made = await formCanvas(source, active);
      result = await encodeCanvas(made.canvas, formOptions(p));
      name += p.kind === 'photo' ? '_photo' : '_signature';
    } else if (tool === 'save') {
      result = await encodeCanvas(source, saveOptions(p));
    } else {
      const canvas = canApply ? await finished() : source;
      result = await encodeCanvas(canvas, plainOptions(canvas, active));
      name += '_edited';
    }
    name += `.${extensionOf(result.type)}`;
    saveBlob(result.blob, name);
    if (result.fits) said(name, result.blob, result.note);
    else toast.warning(`${name} was downloaded, but it is ${sizeText(result.blob.size)}. ${result.note}.`);
  });

  const copy = () => run('Copying…', async () => {
    const canvas = canApply ? await finished() : tool === 'form' ? (await formCanvas(source, active)).canvas : source;
    try {
      await navigator.clipboard.write([new ClipboardItem({ 'image/png': new Promise((resolve) => { canvas.toBlob(resolve, 'image/png'); }) })]);
      toast.success('Copied. Paste it into Word, an email or a chat.');
    } catch {
      throw new Error('This browser did not allow copying. Use Download instead.');
    }
  });

  const keepForm = () => run('Applying…', async () => {
    pictures.commit(active.id, (await formCanvas(source, active)).canvas);
    toast.success('The picture is now this size. Undo brings the original back.');
    setTool('crop');
    resetPicture('crop');
    setTouched(false);
    setIdle(true);
  });

  const downloadSheet = (kind) => run('Making the sheet…', async () => {
    const { layout } = sheetView;
    const name = `${sheet.all ? 'photos' : baseName(active.name)}_print_sheet`;
    if (kind === 'png') {
      const [page] = renderSheet(ready, sheetPlan, { dpi: 300, onlyPage: 0 }).pages;
      const { blob } = await encodeCanvas(page, { type: 'image/png', dpi: 300 });
      saveBlob(blob, `${name}.png`);
      said(`${name}.png`, blob, layout.pages.length > 1 ? 'This is page 1 only. The PDF has every page' : '');
      return;
    }
    const { jsPDF } = await import('jspdf');
    const pdf = new jsPDF({ unit: 'mm', format: [layout.pw, layout.ph], orientation: layout.pw > layout.ph ? 'landscape' : 'portrait' });
    const pictureData = ready.map((c) => c.toDataURL('image/jpeg', 0.95));
    layout.pages.forEach((cells, i) => {
      if (i) pdf.addPage([layout.pw, layout.ph], layout.pw > layout.ph ? 'landscape' : 'portrait');
      cells.forEach((c) => {
        const at = c.index % ready.length;
        pdf.addImage(pictureData[at], 'JPEG', c.x, c.y, c.w, c.h, `photo${at}`);
        if (sheet.lines) {
          pdf.setDrawColor(156, 163, 175);
          pdf.setLineWidth(0.1);
          pdf.rect(c.x, c.y, c.w, c.h);
        }
      });
    });
    const blob = pdf.output('blob');
    saveBlob(blob, `${name}.pdf`);
    said(`${name}.pdf`, blob);
  });

  const join = () => run('Joining…', async () => {
    const canvas = renderCombine(ready, settings.combine);
    pictures.addCanvas(canvas, 'joined.png');
    toast.success('Joined into a new picture. Choose how to save it.');
    setTool('save');
    setTouched(false);
  });

  const drawHtml = () => run('Drawing…', async () => {
    const [w, h] = [Math.round(Number(p.w)), Math.round(Number(p.h))];
    if (!(w >= 1 && h >= 1) || tooLarge(w, h)) throw new Error('Type a width and height that the browser can draw.');
    const { htmlToXhtml } = await import('../utils/pdf/htmlToPdf');
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}"><foreignObject width="100%" height="100%"><div xmlns="http://www.w3.org/1999/xhtml">${htmlToXhtml(p.code)}</div></foreignObject></svg>`;
    const img = await loadImage(`data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`).catch(() => { throw new Error('This HTML could not be drawn. Check it for unusual characters.'); });
    const canvas = makeCanvas(w, h);
    context(canvas).drawImage(img, 0, 0);
    pictures.addCanvas(canvas, 'html.png');
    setTool('save');
    setSettings((all) => ({ ...all, save: { ...all.save, type: 'image/png', way: 'quality' } }));
  });

  /* ---------- The same for every open picture ---------- */
  const makeAll = async () => {
    stopBatch.current = false;
    const list = docs;
    const results = [];
    setBatch({ total: list.length, results, done: false });
    for (const doc of list) {
      if (stopBatch.current) break;
      const row = { id: doc.id, name: doc.name, thumb: doc.thumb };
      try {
        const canvas = await pictures.canvasOf(doc);
        let out = canvas;
        let result;
        if (tool === 'form') {
          const made = await formCanvas(canvas, doc, true);
          result = await encodeCanvas(made.canvas, formOptions(p));
          if (p.kind === 'photo' && made.info.faces === 0) row.warn = 'No face found. Check it';
          if (p.kind === 'photo' && made.info.faces > 1) row.warn = `${made.info.faces} faces found. Check it`;
        } else if (tool === 'save') {
          result = await encodeCanvas(canvas, saveOptions(p));
        } else {
          out = (await renderers[tool](canvas, p, { full: canvas })).canvas;
          result = await encodeCanvas(out, plainOptions(out, doc));
        }
        Object.assign(row, { blob: result.blob, size: result.blob.size, width: result.width, height: result.height, ext: extensionOf(result.type) });
        if (!result.fits) row.warn = result.note || 'Outside the size limit';
      } catch (err) {
        row.error = err.message;
      }
      results.push(row);
      setBatch({ total: list.length, results: [...results], done: false });
      await new Promise((resolve) => { setTimeout(resolve, 0); });
    }
    setBatch({ total: list.length, results: [...results], done: true });
  };

  const downloadZip = () => run('Making the ZIP…', async () => {
    const { default: JSZip } = await import('jszip');
    const zip = new JSZip();
    const used = new Set();
    batch.results.filter((r) => r.blob).forEach((r) => {
      let name = `${baseName(r.name)}.${r.ext}`;
      for (let n = 2; used.has(name.toLowerCase()); n += 1) name = `${baseName(r.name)} (${n}).${r.ext}`;
      used.add(name.toLowerCase());
      zip.file(name, r.blob);
    });
    const blob = await zip.generateAsync({ type: 'blob', compression: 'STORE' });
    saveBlob(blob, 'pictures.zip');
    said('pictures.zip', blob);
  });
  const closeBatch = useCallback(() => {
    stopBatch.current = true;
    setBatch(null);
  }, []);
  const closeCamera = useCallback(() => setCamera(false), []);

  /* ---------- Settings that need the picture ---------- */
  const turned = source ? (settings.crop.turns % 2 ? [source.height, source.width] : [source.width, source.height]) : [1, 1];
  const shape = turned[0] / turned[1];
  const boxRatio = settings.crop.ratio === 'free' ? 0 : Number(settings.crop.ratio) / shape;
  const placeFile = async (chosen) => {
    try {
      set({ image: await fileToCanvas(chosen), name: chosen.name, box: null });
    } catch (err) {
      toast.error(err.message);
    }
  };

  const ctx = {
    info: shown?.info || {},
    count: docs.length,
    docs,
    others: docs.filter((d) => d.id !== active?.id).slice(0, 12),
    size: source || { width: 0, height: 0 },
    original: active?.size || 0,
    file,
    seeThrough,
    working: Boolean(busy),
    ownPresets,
    placed: Boolean(frame),
    turnedSize: turned,
    sheet: sheetView?.layout,
    setFrame: (f) => pictures.setFrame(active.id, p.kind, f),
    move: pictures.move,
    remove: pictures.remove,
    open: openTool,
    placeFile,
    placeDoc: async (d) => set({ image: await pictures.canvasOf(d), name: d.name, box: null }),
    savePreset: (name) => {
      const preset = { id: `own-${Date.now()}`, name, kind: p.kind, w: Math.round(p.w), h: Math.round(p.h), min: Number(p.min) || 0, max: Number(p.max) || 0 };
      const list = [...ownPresets, preset];
      setOwnPresets(list);
      set({ preset: preset.id });
      if (!saveOwnPresets(list)) toast.warning('This size is kept only until you close the page, because the browser blocks saving.');
      else toast.success(`"${name}" is in your list of sizes.`);
    },
    forgetPreset: (id) => {
      const list = ownPresets.filter((x) => x.id !== id);
      setOwnPresets(list);
      saveOwnPresets(list);
      set({ preset: 'custom' });
    },
    setRatio: (ratio) => {
      if (ratio === 'free') return set({ ratio });
      const r = Number(ratio) / shape;
      const w = Math.min(1, r) * 0.96;
      const h = w / r;
      return set({ ratio, box: { x: (1 - w) / 2, y: (1 - h) / 2, w, h } });
    },
    hideFaces: () => run('Looking for faces…', async () => {
      const { findFaces } = await import('../utils/image/vision');
      const faces = await findFaces(source);
      if (!faces.length) {
        toast.warning('No faces were found. Drag over the places to hide.');
        return;
      }
      const areas = faces.map((f) => {
        const [x, y] = [clamp(f.x - f.w * 0.15, 0, 1), clamp(f.y - f.h * 0.35, 0, 1)];
        return { x, y, w: Math.min(1 - x, f.w * 1.3), h: Math.min(1 - y, f.h * 1.5) };
      });
      set({ areas: [...settings.hide.areas, ...areas] });
      toast.info(`${faces.length} ${faces.length === 1 ? 'face' : 'faces'} hidden. Check that none was missed.`);
    })
  };

  /* ---------- What can be done on the picture itself ---------- */
  const overlay = () => {
    if (!shown || comparing || busy) return null;
    if (tool === 'form' && shown.info.frame) {
      const { frame: now, step, area } = shown.info;
      return (
        <Surface
          cursor="grab"
          onDown={() => now}
          onDrag={(at, from, begin) => ctx.setFrame({ ...begin, cx: begin.cx - (at.x - from.x) * p.w * step.x, cy: begin.cy - (at.y - from.y) * p.h * step.y })}
        >
          {p.kind === 'photo' && <div className="it-guide" style={{ height: `${area.h * 100}%` }}><i /></div>}
        </Surface>
      );
    }
    if (idle) return null;
    if (tool === 'background') {
      const mode = shown.info.mode;
      if (p.brush !== 'off') {
        const size = (p.brushSize / 100) * Math.max(source.width, source.height);
        return (
          <Surface
            cursor="none"
            onHover={setBrushAt}
            onDown={(at) => { set({ strokes: [...p.strokes, { kind: p.brush, size: p.brushSize / 100, points: [[at.x, at.y]] }] }); }}
            onDrag={(at) => setSettings((all) => {
              const { strokes } = all.background;
              const last = strokes[strokes.length - 1];
              return { ...all, background: { ...all.background, strokes: [...strokes.slice(0, -1), { ...last, points: [...last.points, [at.x, at.y]] }] } };
            })}
          >
            {brushAt && <span className={`it-brush is-${p.brush}`} style={{ left: `${brushAt.x * 100}%`, top: `${brushAt.y * 100}%`, width: `${(size / source.width) * 100}%`, height: `${(size / source.height) * 100}%` }} />}
          </Surface>
        );
      }
      if (mode === 'color') {
        return (
          <Surface onDown={(at) => {
            const [x, y] = [clamp(Math.floor(at.x * small.width), 0, small.width - 1), clamp(Math.floor(at.y * small.height), 0, small.height - 1)];
            set({ picked: Array.from(context(small).getImageData(x, y, 1, 1).data.slice(0, 3)) });
          }}
          />
        );
      }
      const line = shown.info.outline;
      return line && <div className="it-outline" style={{ left: `${line.x * 100}%`, top: `${line.y * 100}%`, width: `${line.w * 100}%`, height: `${line.h * 100}%` }} />;
    }
    if (tool === 'crop') {
      return (
        <Surface onDrag={(at, from) => { const box = boxBetween(from, at, boxRatio); if (box.w > 0.01 && box.h > 0.01) set({ box }); }}>
          {p.box && <Box kind="crop" label="What to keep" box={p.box} ratio={boxRatio} onChange={(box) => set({ box })} />}
        </Surface>
      );
    }
    if (tool === 'hide') {
      return (
        <Surface
          onDown={() => p.areas}
          onDrag={(at, from, before) => {
            const box = boxBetween(from, at);
            if (box.w < 0.008 || box.h < 0.004) return;
            setDrawing(true);
            set({ areas: [...before, box] });
          }}
          onUp={() => setDrawing(false)}
        >
          {p.areas.map((a, i) => (
            <Box
              key={i}
              label={`hidden place ${i + 1}`}
              box={a}
              onChange={(box) => set({ areas: p.areas.map((x, k) => (k === i ? box : x)) })}
              onRemove={drawing ? undefined : () => set({ areas: p.areas.filter((_, k) => k !== i) })}
            />
          ))}
        </Surface>
      );
    }
    if (tool === 'flatten') return <Corners corners={p.corners} onChange={(corners) => set({ corners })} />;
    if (tool === 'place' && stamp && placeBox) {
      return (
        <Box kind="place" label={p.name || 'Added picture'} free box={placeBox} ratio={placeBox.w / placeBox.h} onChange={(box) => set({ box })} onRemove={() => set({ image: null, box: null })}>
          <StampView image={stamp} opacity={p.opacity} angle={p.angle} />
        </Box>
      );
    }
    if (tool === 'watermark' && !p.tile) {
      return <Surface cursor="move" onDown={(at) => { set({ x: clamp(at.x, 0, 1), y: clamp(at.y, 0, 1) }); }} onDrag={(at) => set({ x: clamp(at.x, 0, 1), y: clamp(at.y, 0, 1) })} />;
    }
    return null;
  };

  /* ---------- The page ---------- */
  const Panel = PANELS[tool];
  const open = docs.length > 0;
  const showStart = !open && !(started && (tool === 'sign' || tool === 'html'));
  const several = docs.length > 1 && FOR_ALL.includes(tool);
  const view = tool === 'sheet' ? sheetView?.pages[0] : tool === 'combine' ? joined : comparing ? active?.original : shown?.canvas;
  const hint = {
    form: 'Drag the picture to move it',
    crop: 'Drag to choose what to keep',
    hide: 'Drag over what you want to hide',
    flatten: 'Put the dots on the corners of the page',
    watermark: p.tile ? '' : 'Click or drag to move the words',
    place: p.image ? 'Drag it into place. Pull a corner to change its size' : '',
    sheet: sheetView?.layout.pages.length > 1 ? `Page 1 of ${sheetView.layout.pages.length}` : ''
  }[tool];
  const sized = tool === 'form' ? [p.w, p.h] : shown?.info.size || (source ? [source.width, source.height] : null);
  const blocked = !source || Boolean(busy);

  return (
    <div
      className={`image-tools ${dropping ? 'is-dropping' : ''}`}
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
      <input ref={input} type="file" accept="image/*,.svg,.heic" multiple hidden data-no-drop aria-label="Choose pictures" onChange={(e) => { const list = Array.from(e.target.files); e.target.value = ''; addFiles(list); }} />
      <ToolTopBar
        title="Image Tools & Signature Studio"
        icon={Sparkles}
        compact
        maxWidth={null}
        actions={open && (
          <>
            <button type="button" className="secondary it-head" disabled={!active?.undo.length || Boolean(busy)} onClick={() => stepBack('undo')} title="Undo (Ctrl or ⌘ Z)"><Undo2 size={15} /><span>Undo</span></button>
            <button type="button" className="secondary it-head" disabled={!active?.redo.length || Boolean(busy)} onClick={() => stepBack('redo')} title="Redo (Shift and Ctrl or ⌘ Z)" aria-label="Redo"><Redo2 size={15} /></button>
            <button type="button" className="secondary it-head" disabled={!active?.undo.length || Boolean(busy)} onClick={startOver} title="Go back to the picture as you opened it"><RotateCcw size={15} /><span>Start over</span></button>
            <button type="button" className="secondary it-head" onClick={() => input.current.click()}><ImagePlus size={15} /><span>Add pictures</span></button>
          </>
        )}
      />

      {showStart ? (
        <main className="it-start">
          <button type="button" className="it-drop" onClick={() => input.current.click()}>
            <Images size={34} />
            <strong>Drop pictures here, or click to choose</strong>
            <span>PNG, JPG, WebP or SVG, one or many. You can also paste with Ctrl or ⌘ V.</span>
          </button>
          <div className="it-row it-start__more">
            <button type="button" className="secondary" onClick={() => setCamera(true)}><Camera size={15} /> Use the camera</button>
            <button type="button" className="secondary" onClick={() => openTool('html')}>HTML to picture</button>
          </div>
          <h2>What do you want to do?</h2>
          <div className="it-goals">
            {GOALS.map((g) => {
              const Icon = g.icon;
              return <button key={g.title} type="button" onClick={() => startGoal(g)}><Icon size={20} /><span><strong>{g.title}</strong><small>{g.text}</small></span></button>;
            })}
          </div>
          <p className="it-private">Your pictures stay on this computer. Nothing is uploaded, and location details are left out of every file you save.</p>
        </main>
      ) : (
        <div className="it-work">
          <nav className="it-tools" aria-label="Picture tools">
            {TOOL_GROUPS.map((g) => (
              <div key={g.name}>
                <h3>{g.name}</h3>
                {g.tools.map((t) => {
                  const Icon = t.icon;
                  return <button key={t.id} type="button" aria-current={t.id === tool ? 'page' : undefined} title={`${t.name}. ${t.hint}`} onClick={() => openTool(t.id)}><Icon size={16} /><span className="it-tools__long">{t.name}</span><span className="it-tools__short">{t.short}</span></button>;
                })}
              </div>
            ))}
          </nav>

          {tool === 'sign' ? (
            <SignatureStudio
              onSave={(blob, name) => { saveBlob(blob, name); said(name, blob); }}
              onPhoto={() => { openTool('background', { mode: 'signature' }); input.current.click(); }}
              onCamera={() => { openTool('background', { mode: 'signature' }); setCamera(true); }}
              onUse={(canvas, where) => {
                if (where === 'place' && open) {
                  openTool('place', { image: canvas, name: 'Signature', box: null, dropPaper: false });
                  return;
                }
                if (where === 'place') {
                  openTool('place', { image: canvas, name: 'Signature', box: null, dropPaper: false });
                  input.current.click();
                  return;
                }
                pictures.addCanvas(canvas, 'signature.png');
                openTool('form', { preset: 'sign-small', kind: 'signature', w: 140, h: 60, min: 10, max: 20, dpi: 0, clean: true, ink: 'keep' });
              }}
            />
          ) : (
            <>
              <main className="it-main">
                {open ? <Stage canvas={view} zoom={zoom} onZoom={setZoom} label={comparing ? 'The original picture' : active?.name || 'Picture'}>{overlay()}</Stage> : (
                  <div className="it-stage is-empty">
                    {tool === 'html' ? <p>Your HTML shows here as a picture after you press Draw.</p> : <button type="button" onClick={() => input.current.click()}><ImagePlus size={16} /> Choose a picture</button>}
                  </div>
                )}
                {(busy || thinking || (active && !source)) && <div className="it-busy" role="status"><i className="spin" />{busy || 'Working…'}</div>}
                {shown?.error && !busy && <div className="it-problem" role="alert"><TriangleAlert size={16} />{shown.error}</div>}
                {open && (
                  <div className="it-bar">
                    <span className="it-bar__info">{tool !== 'sheet' && tool !== 'combine' && sized && <strong>{sized[0]} × {sized[1]} px</strong>}{hint && <span>{hint}</span>}</span>
                    {active?.original && tool !== 'sheet' && tool !== 'combine' && (
                      <button
                        type="button"
                        className="secondary"
                        aria-pressed={comparing}
                        title="Hold to see the original"
                        onPointerDown={() => setComparing(true)}
                        onPointerUp={() => setComparing(false)}
                        onPointerLeave={() => setComparing(false)}
                        onPointerCancel={() => setComparing(false)}
                        onKeyDown={(e) => { if (e.key === ' ' || e.key === 'Enter') setComparing(true); }}
                        onKeyUp={() => setComparing(false)}
                      >
                        <SplitSquareHorizontal size={14} /> Hold for original
                      </button>
                    )}
                    <div className="it-zoom">
                      <button type="button" className="ui-icon-btn" aria-label="Zoom out" disabled={zoom <= 0.5} onClick={() => setZoom((z) => Math.max(0.5, z / 1.3))}><Minus size={14} /></button>
                      <button type="button" className="it-link" title="Fit to the window" onClick={() => setZoom(1)}>{zoom === 1 ? 'Fit' : `${Math.round(zoom * 100)}%`}</button>
                      <button type="button" className="ui-icon-btn" aria-label="Zoom in" disabled={zoom >= 8} onClick={() => setZoom((z) => Math.min(8, z * 1.3))}><Plus size={14} /></button>
                    </div>
                  </div>
                )}
                {docs.length > 1 && (
                  <div className="it-strip" aria-label="Open pictures">
                    {docs.map((d) => (
                      <div key={d.id} className={d.id === active?.id ? 'is-on' : ''}>
                        <button type="button" title={d.name} aria-label={`Open ${d.name}`} aria-pressed={d.id === active?.id} onClick={() => openPicture(d.id)}>
                          {d.thumb && d.thumb !== 'none' ? <img src={d.thumb} alt="" /> : <span className="ui-skeleton" />}
                          {(d.undo.length > 0 || Object.values(d.frames).some(Boolean)) && <i title="Changed" />}
                        </button>
                        <button type="button" className="it-strip__close" aria-label={`Close ${d.name}`} onClick={() => pictures.remove(d.id)}><X size={11} /></button>
                      </div>
                    ))}
                    <button type="button" className="it-link" onClick={pictures.clear}>Close all</button>
                  </div>
                )}
              </main>

              <aside className="it-panel" aria-label={`${TOOLS[tool].name} settings`}>
                <div className="it-panel__body">
                  <div><h2>{TOOLS[tool].name}</h2><p>{TOOLS[tool].hint}</p></div>
                  <Panel key={tool} p={p} set={set} ctx={ctx} />
                </div>
                <div className="it-panel__foot">
                  {file && (
                    <div className={`it-size ${file.fits ? 'is-good' : 'is-bad'}`} role="status">
                      {file.fits ? <CheckCircle2 size={18} /> : <TriangleAlert size={18} />}
                      <div>
                        <strong>{sizeText(file.blob.size)}</strong> · {file.width} × {file.height} px
                        <small>{file.note || (tool === 'form' && (p.max || p.min) ? `Within ${p.min ? `${p.min} to ` : ''}${p.max} KB` : 'Ready to download')}</small>
                      </div>
                    </div>
                  )}
                  {edits && (
                    <>
                      <button type="button" disabled={blocked || !canApply} onClick={apply}>{idle ? <><CheckCircle2 size={15} /> Applied</> : 'Apply'}</button>
                      <div className="it-row">
                        <button type="button" className="secondary" disabled={blocked} onClick={download}><Download size={15} /> Download</button>
                        <button type="button" className="secondary" disabled={blocked} onClick={copy}><Copy size={15} /> Copy</button>
                      </div>
                    </>
                  )}
                  {(tool === 'form' || tool === 'save') && (
                    <>
                      <button type="button" disabled={blocked || Boolean(shown?.error)} onClick={download}><Download size={15} /> Download {tool === 'form' ? p.kind : extensionOf(p.type).toUpperCase()}</button>
                      {tool === 'form' && !several && <button type="button" className="secondary" disabled={blocked || Boolean(shown?.error)} onClick={keepForm}>Keep editing at this size</button>}
                    </>
                  )}
                  {several && (tool === 'form' || tool === 'save' || canApply) && <button type="button" className="secondary" disabled={Boolean(busy)} onClick={makeAll}><Files size={15} /> Do this to all {docs.length} pictures</button>}
                  {tool === 'sheet' && (
                    <>
                      <button type="button" disabled={Boolean(busy) || !sheetView?.pages.length} onClick={() => downloadSheet('pdf')}><Download size={15} /> Download PDF to print</button>
                      <button type="button" className="secondary" disabled={Boolean(busy) || !sheetView?.pages.length} onClick={() => downloadSheet('png')}>Download as a picture</button>
                    </>
                  )}
                  {tool === 'combine' && <button type="button" disabled={Boolean(busy) || docs.length < 2 || !ready} onClick={join}>Join {docs.length} pictures</button>}
                  {tool === 'html' && <button type="button" disabled={Boolean(busy)} onClick={drawHtml}>Draw</button>}
                </div>
              </aside>
            </>
          )}
        </div>
      )}

      {camera && (
        <Dialog title="Take a photo" onClose={closeCamera}>
          <ScanCamera count={docs.length} label="Take photo" fileName={`photo_${docs.length + 1}.jpg`} onCapture={(shot) => { setCamera(false); addFiles([shot]); }} />
        </Dialog>
      )}

      {batch && (
        <Dialog
          wide
          title={batch.done ? `${batch.results.filter((r) => r.blob).length} of ${batch.total} pictures are ready` : `Working on ${Math.min(batch.total, batch.results.length + 1)} of ${batch.total}…`}
          onClose={closeBatch}
          footer={(
            <>
              <button type="button" className="ui-btn" onClick={closeBatch}>{batch.done ? 'Close' : 'Stop'}</button>
              <button type="button" className="ui-btn ui-btn--primary" disabled={!batch.done || Boolean(busy) || !batch.results.some((r) => r.blob)} onClick={downloadZip}><Download size={15} /> Download ZIP</button>
            </>
          )}
        >
          <progress value={batch.results.length} max={batch.total} aria-label="Pictures done" />
          {batch.done && batch.results.some((r) => r.warn || r.error) && <p className="it-note is-warning">{batch.results.filter((r) => r.warn || r.error).length} need a look. They are listed first. Open one, place it by hand, then run this again. Your placing is kept.</p>}
          <ul className="it-results">
            {[...batch.results].sort((a, b) => (batch.done ? Number(Boolean(b.error)) - Number(Boolean(a.error)) || Number(Boolean(b.warn)) - Number(Boolean(a.warn)) : 0)).map((r) => (
              <li key={r.id}>
                {r.thumb && r.thumb !== 'none' ? <img src={r.thumb} alt="" /> : <span />}
                <span><strong>{r.name}</strong><small>{r.blob ? `${r.width} × ${r.height} px, ${sizeText(r.size)}` : ''}</small></span>
                <span className={`ui-pill ${r.error ? 'ui-pill--red' : r.warn ? 'ui-pill--amber' : 'ui-pill--green'}`}>{r.error || r.warn || 'Ready'}</span>
                {batch.done && (r.warn || r.error) && <button type="button" className="it-link" onClick={() => { closeBatch(); openPicture(r.id); }}>Open</button>}
              </li>
            ))}
          </ul>
        </Dialog>
      )}
      {dropping && <div className="it-dropping">Drop to open</div>}
    </div>
  );
}
