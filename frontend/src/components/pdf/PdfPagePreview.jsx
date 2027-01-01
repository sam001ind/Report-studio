import { useEffect, useRef, useState } from 'react';
import { ChevronLeft, ChevronRight } from 'lucide-react';
import usePdfDocument from './usePdfDocument';

/**
 * One page on screen. Positions are in points from the bottom left of the page.
 * onPlace(x, y, page) is called on a click, onDraw({ page, x, y, w, h }) after dragging a box.
 */
export default function PdfPagePreview({ file, hint, marks = [], onPlace, onDraw, onPageInfo }) {
  const { doc, error, loading } = usePdfDocument(file);
  const [pageNumber, setPageNumber] = useState(1);
  const [size, setSize] = useState(null);
  const [drag, setDrag] = useState(null);
  const canvasRef = useRef(null);
  const infoRef = useRef(onPageInfo);
  useEffect(() => { infoRef.current = onPageInfo; });
  const current = doc ? Math.min(pageNumber, doc.numPages) : 1;

  useEffect(() => {
    if (!doc) return undefined;
    let stopped = false;
    (async () => {
      const { renderPage } = await import('../../utils/pdf/reader');
      const page = await doc.getPage(current);
      const view = page.getViewport({ scale: 1 });
      const drawn = await renderPage(page, Math.min(2, 1400 / view.width));
      if (stopped || !canvasRef.current) return;
      canvasRef.current.width = drawn.width;
      canvasRef.current.height = drawn.height;
      canvasRef.current.getContext('2d').drawImage(drawn, 0, 0);
      setSize({ width: view.width, height: view.height });
      infoRef.current?.({ page: current, pages: doc.numPages, width: view.width, height: view.height });
    })().catch(() => {});
    return () => { stopped = true; };
  }, [doc, current]);

  if (error) return <div className="og-status-pill is-error" style={{ whiteSpace: 'normal' }}>{error}</div>;
  if (loading || !doc) return <div style={{ fontSize: '12.5px', color: 'var(--muted)' }}>Opening the file…</div>;

  const toPoint = (e) => {
    const box = canvasRef.current.getBoundingClientRect();
    const fx = Math.min(1, Math.max(0, (e.clientX - box.left) / box.width));
    const fy = Math.min(1, Math.max(0, (e.clientY - box.top) / box.height));
    return { x: fx * size.width, y: (1 - fy) * size.height };
  };
  const boxOf = (d) => ({ x: Math.min(d.from.x, d.to.x), y: Math.min(d.from.y, d.to.y), w: Math.abs(d.from.x - d.to.x), h: Math.abs(d.from.y - d.to.y) });
  const shown = marks.filter((m) => m.page === undefined || m.page === current - 1);
  if (drag && onDraw) shown.push({ ...boxOf(drag), color: 'rgba(0,0,0,0.55)' });
  const pct = (v, total) => `${(v / total) * 100}%`;

  return (
    <div className="card" style={{ margin: 0, padding: '12px 14px' }}>
      <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '10px', flexWrap: 'wrap' }}>
        <span style={{ fontSize: '12.5px', color: 'var(--muted)', flex: 1, minWidth: '180px' }}>{hint}</span>
        <button type="button" className="ui-btn ui-btn--sm" aria-label="Previous page" disabled={current <= 1} onClick={() => setPageNumber(current - 1)}><ChevronLeft size={14} /></button>
        <span style={{ fontSize: '12.5px', fontWeight: 600 }}>Page {current} of {doc.numPages}</span>
        <button type="button" className="ui-btn ui-btn--sm" aria-label="Next page" disabled={current >= doc.numPages} onClick={() => setPageNumber(current + 1)}><ChevronRight size={14} /></button>
      </div>
      <div style={{ display: 'flex', justifyContent: 'center' }}>
        <div
          data-testid="pdf-page"
          style={{ position: 'relative', maxWidth: '100%', width: size && size.width > size.height ? '100%' : 'min(100%, 620px)', border: '1px solid var(--line)', cursor: onPlace || onDraw ? 'crosshair' : 'default', touchAction: onDraw ? 'none' : 'auto' }}
          onPointerDown={(e) => {
            if (!size || (!onDraw && !onPlace)) return;
            const p = toPoint(e);
            if (onPlace) onPlace(p.x, p.y, current - 1);
            else {
              e.currentTarget.setPointerCapture(e.pointerId);
              setDrag({ from: p, to: p });
            }
          }}
          onPointerMove={(e) => drag && setDrag({ ...drag, to: toPoint(e) })}
          onPointerUp={() => {
            if (!drag) return;
            const b = boxOf(drag);
            setDrag(null);
            if (b.w > 3 && b.h > 3) onDraw({ ...b, page: current - 1 });
          }}
        >
          <canvas ref={canvasRef} style={{ display: 'block', width: '100%' }} />
          {size && shown.map((m, i) => (
            <div
              key={i}
              style={{
                position: 'absolute', left: pct(m.x, size.width), bottom: pct(m.y, size.height),
                width: m.w ? pct(m.w, size.width) : undefined, height: m.h ? pct(m.h, size.height) : undefined,
                background: m.color, border: m.border, color: m.ink, pointerEvents: 'none', overflow: 'visible', containerType: 'normal'
              }}
            >
              {m.content}
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}
