import { useEffect, useState } from 'react';
import { ChevronLeft, ChevronRight, Minus, Plus } from 'lucide-react';
import usePdfDocument from './usePdfDocument';
import Stage from '../image/Stage';

const SHARP = 1500; // pixels on the long side

/** The page as a picture: { file, page, canvas, width, height } with the size in points. */
export function usePageCanvas(file, page) {
  const { doc } = usePdfDocument(file);
  const [state, setState] = useState(null);
  useEffect(() => {
    if (!doc) return undefined;
    let stopped = false;
    (async () => {
      const { renderPage } = await import('../../utils/pdf/reader');
      const pdfPage = await doc.getPage(Math.min(doc.numPages, page + 1));
      const view = pdfPage.getViewport({ scale: 1 });
      const canvas = await renderPage(pdfPage, SHARP / Math.max(view.width, view.height));
      if (!stopped) setState({ file, page, canvas, width: view.width, height: view.height, pdfPage });
    })().catch(() => {});
    return () => { stopped = true; };
  }, [doc, file, page]);
  return state?.file === file && state.page === page ? state : null;
}

/** One page, as large as fits. `children` lie over it, `canvas` can stand in for the page itself. */
export default function PdfPagePreview({ page, pages, onPage, canvas, hint, label, children }) {
  const [zoom, setZoom] = useState(1);
  const [typed, setTyped] = useState(null);
  const go = (n) => onPage(Math.max(0, Math.min(pages - 1, n)));
  const finish = () => {
    if (typed) go(Number(typed) - 1);
    setTyped(null);
  };
  return (
    <>
      <Stage canvas={canvas} zoom={zoom} onZoom={setZoom} label={label}>{children}</Stage>
      <div className="it-bar">
        <span className="it-bar__info"><span>{hint}</span></span>
        {pages > 1 && (
          <div className="it-zoom" role="group" aria-label="Page">
            <button type="button" className="ui-icon-btn" aria-label="Previous page" disabled={page <= 0} onClick={() => go(page - 1)}><ChevronLeft size={15} /></button>
            <input
              className="pt-pageno" inputMode="numeric" aria-label="Page number" value={typed ?? page + 1}
              onChange={(e) => setTyped(e.target.value.replace(/\D/g, ''))} onBlur={finish} onKeyDown={(e) => { if (e.key === 'Enter') finish(); }}
            />
            <span>of {pages}</span>
            <button type="button" className="ui-icon-btn" aria-label="Next page" disabled={page >= pages - 1} onClick={() => go(page + 1)}><ChevronRight size={15} /></button>
          </div>
        )}
        <div className="it-zoom">
          <button type="button" className="ui-icon-btn" aria-label="Zoom out" disabled={zoom <= 0.5} onClick={() => setZoom((z) => Math.max(0.5, z / 1.3))}><Minus size={14} /></button>
          <button type="button" className="it-link" title="Fit to the window" onClick={() => setZoom(1)}>{zoom === 1 ? 'Fit' : `${Math.round(zoom * 100)}%`}</button>
          <button type="button" className="ui-icon-btn" aria-label="Zoom in" disabled={zoom >= 8} onClick={() => setZoom((z) => Math.min(8, z * 1.3))}><Plus size={14} /></button>
        </div>
      </div>
    </>
  );
}
