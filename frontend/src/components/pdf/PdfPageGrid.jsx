import { useEffect, useRef, useState } from 'react';
import { ArrowLeft, ArrowRight, Copy, RotateCw, Trash2 } from 'lucide-react';
import usePdfDocument from './usePdfDocument';

/** A small picture of one page, drawn only when it scrolls into view. */
function Thumb({ doc, index, turn = 0 }) {
  const holder = useRef(null);
  const [src, setSrc] = useState('');
  useEffect(() => {
    let stopped = false;
    const watcher = new IntersectionObserver(async ([entry]) => {
      if (!entry.isIntersecting) return;
      watcher.disconnect();
      try {
        const { renderPage } = await import('../../utils/pdf/reader');
        const page = await doc.getPage(index + 1);
        const canvas = await renderPage(page, 260 / page.getViewport({ scale: 1 }).width);
        if (!stopped) setSrc(canvas.toDataURL('image/jpeg', 0.8));
      } catch {
        // the file was closed while this page was being drawn
      }
    }, { rootMargin: '300px' });
    watcher.observe(holder.current);
    return () => {
      stopped = true;
      watcher.disconnect();
    };
  }, [doc, index]);
  return (
    <div ref={holder} style={{ height: '150px', display: 'flex', alignItems: 'center', justifyContent: 'center', overflow: 'hidden' }}>
      {src ? <img src={src} alt={`Page ${index + 1}`} style={{ maxWidth: '100%', maxHeight: '100%', transform: `rotate(${turn}deg)${turn % 180 ? ' scale(0.72)' : ''}`, border: '1px solid var(--line)' }} /> : <span style={{ fontSize: '11px', color: 'var(--muted)' }}>…</span>}
    </div>
  );
}

/**
 * All pages of a PDF. With `onOrder` the pages can be moved, turned, copied and removed;
 * with `onToggle` a click marks a page.
 */
export default function PdfPageGrid({ file, order, onOrder, selected, onToggle, onReady }) {
  const { doc, error, loading } = usePdfDocument(file);
  const [dragFrom, setDragFrom] = useState(null);
  const readyRef = useRef(onReady);
  useEffect(() => { readyRef.current = onReady; });
  useEffect(() => { if (doc) readyRef.current?.(doc.numPages); }, [doc]);

  if (error) return <div className="og-status-pill is-error" style={{ whiteSpace: 'normal' }}>{error}</div>;
  if (loading || !doc) return <div style={{ fontSize: '12.5px', color: 'var(--muted)' }}>Opening the file…</div>;

  const pages = onOrder ? order || [] : Array.from({ length: doc.numPages }, (_, index) => ({ index, turn: 0 }));
  const change = (fn) => { const next = [...pages]; fn(next); onOrder(next); };
  const move = (from, to) => change((list) => { const [item] = list.splice(from, 1); list.splice(to, 0, item); });
  const small = { padding: '3px 5px', lineHeight: 0 };

  return (
    <div className="card" style={{ margin: 0, padding: '12px 14px' }}>
      <div style={{ fontSize: '12.5px', color: 'var(--muted)', marginBottom: '10px' }}>
        {onOrder ? 'Drag a page to move it, or use the buttons under it.' : 'Click the pages to remove.'}
      </div>
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(140px, 1fr))', gap: '10px' }}>
        {pages.map((p, i) => {
          const marked = selected?.includes(p.index);
          return (
            <div
              key={p.key ?? p.index}
              draggable={Boolean(onOrder)}
              onDragStart={(e) => { setDragFrom(i); e.dataTransfer.effectAllowed = 'move'; }}
              onDragOver={(e) => { if (dragFrom !== null) e.preventDefault(); }}
              onDrop={(e) => { if (dragFrom === null) return; e.preventDefault(); e.stopPropagation(); move(dragFrom, i); setDragFrom(null); }}
              onDragEnd={() => setDragFrom(null)}
              style={{ border: `1.5px solid ${marked ? 'var(--danger-ink)' : 'var(--line)'}`, background: marked ? 'var(--danger-soft)' : 'var(--bg)', borderRadius: '8px', padding: '8px', opacity: dragFrom === i ? 0.4 : 1, cursor: onOrder ? 'grab' : 'pointer' }}
            >
              {onToggle ? (
                <button type="button" aria-pressed={marked} onClick={() => onToggle(p.index)} style={{ all: 'unset', display: 'block', width: '100%', cursor: 'pointer' }}>
                  <Thumb doc={doc} index={p.index} />
                  <span style={{ display: 'block', textAlign: 'center', fontSize: '12px', fontWeight: 600, marginTop: '4px', color: marked ? 'var(--danger-ink)' : 'var(--ink)' }}>{marked ? `Page ${p.index + 1}: remove` : `Page ${p.index + 1}`}</span>
                </button>
              ) : (
                <>
                  <Thumb doc={doc} index={p.index} turn={p.turn} />
                  <div style={{ textAlign: 'center', fontSize: '12px', fontWeight: 600, margin: '4px 0' }}>Page {p.index + 1}</div>
                  <div style={{ display: 'flex', justifyContent: 'center', gap: '3px' }}>
                    <button type="button" className="secondary" style={small} title="Move earlier" aria-label={`Move page ${p.index + 1} earlier`} disabled={i === 0} onClick={() => move(i, i - 1)}><ArrowLeft size={12} /></button>
                    <button type="button" className="secondary" style={small} title="Move later" aria-label={`Move page ${p.index + 1} later`} disabled={i === pages.length - 1} onClick={() => move(i, i + 1)}><ArrowRight size={12} /></button>
                    <button type="button" className="secondary" style={small} title="Turn right" aria-label={`Turn page ${p.index + 1}`} onClick={() => change((l) => { l[i] = { ...p, turn: (p.turn + 90) % 360 }; })}><RotateCw size={12} /></button>
                    <button type="button" className="secondary" style={small} title="Make a copy" aria-label={`Copy page ${p.index + 1}`} onClick={() => change((l) => l.splice(i + 1, 0, { ...p, key: `${p.index}-${Date.now()}` }))}><Copy size={12} /></button>
                    <button type="button" className="secondary" style={small} title="Remove" aria-label={`Remove page ${p.index + 1}`} onClick={() => change((l) => l.splice(i, 1))}><Trash2 size={12} /></button>
                  </div>
                </>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
}
