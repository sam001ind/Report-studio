import { useEffect, useRef, useState } from 'react';
import { pagesOrNone } from '../../utils/pdf/items';

const SHARP = 1500;
const WHOLE_LIMIT = 80; // pages; a longer file is shown by its first pages
const sources = new WeakMap();
const cuts = new WeakMap();

/** A small PDF with only the wanted pages, so a preview takes the same time for 2 pages or 2,000. */
const cutOut = async (file, pages) => {
  const key = pages.join();
  const known = cuts.get(file) || new Map();
  cuts.set(file, known);
  if (!known.has(key)) {
    const [{ PDFDocument }, { loadPdf }] = await Promise.all([import('@cantoo/pdf-lib'), import('../../utils/pdf/tools')]);
    if (!sources.has(file)) sources.set(file, loadPdf(file));
    const out = await PDFDocument.create();
    for (const page of await out.copyPages(await sources.get(file), pages)) out.addPage(page);
    if (known.size > 12) known.clear();
    known.set(key, new File([await out.save()], file.name, { type: 'application/pdf' }));
  }
  return known.get(key);
};

/**
 * Runs the real tool on the page in view and shows what comes out, so the screen and the saved file always agree.
 * Gives { canvas, note, pages }. `pages` is set when the tool changes how many pages there are.
 */
export default function useLivePreview({ on, tool, file, page, pages, opts, run }) {
  const [state, setState] = useState(null);
  const [working, setWorking] = useState(false);
  const last = useRef(null);
  useEffect(() => {
    if (!on || !file || !pages) return undefined;
    let stopped = false;
    const show = (result) => { if (!stopped) setState({ ...result, tool, file, page, opts }); };
    const timer = setTimeout(async () => {
      const targets = pagesOrNone(opts.pageRange, pages);
      const whole = tool === 'printLayout';
      if (!whole && !targets.includes(page)) return show({ note: 'This page is not in your list, so it stays as it is' });
      if (tool === 'compress' && opts.compressLevel === 'kb') return show({ note: 'The size is worked out when you download' });
      setWorking(true);
      try {
        const { openPdf, closePdf, renderPage } = await import('../../utils/pdf/reader');
        let bytes = whole && last.current?.opts === opts && last.current.file === file ? last.current.bytes : null;
        if (!bytes) {
          const sample = await cutOut(file, whole ? Array.from({ length: Math.min(pages, WHOLE_LIMIT) }, (_, i) => i) : [page]);
          if (stopped) return undefined;
          const at = { page, total: pages, numbered: targets.length, place: targets.indexOf(page) };
          bytes = (await run([sample], { ...opts, pageRange: '', at })).files[0].bytes;
          last.current = { opts, file, bytes };
        }
        if (stopped) return undefined;
        const doc = await openPdf(bytes);
        try {
          const shown = await doc.getPage(Math.min(whole ? page + 1 : 1, doc.numPages));
          const view = shown.getViewport({ scale: 1 });
          show({ canvas: await renderPage(shown, SHARP / Math.max(view.width, view.height)), pages: whole ? doc.numPages : 0, note: whole && pages > WHOLE_LIMIT ? `Showing the first ${WHOLE_LIMIT} pages` : '' });
        } finally {
          closePdf(doc);
        }
      } catch (err) {
        show({ note: err.alreadySmall ? 'This page is already as small as this setting makes it' : err.message, problem: !err.alreadySmall });
      } finally {
        if (!stopped) setWorking(false);
      }
      return undefined;
    }, 220);
    return () => {
      stopped = true;
      clearTimeout(timer);
      setWorking(false);
    };
  }, [on, tool, file, page, pages, opts, run]);
  // While a setting changes, the last picture stays up instead of flashing back to the plain page
  const fits = on && state && state.tool === tool && state.file === file && (state.page === page || state.pages);
  return fits ? { ...state, working } : { working: on && working };
}
