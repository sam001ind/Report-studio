import { useEffect, useMemo, useRef, useState } from 'react';
import { ArrowLeft, ArrowRight, Copy, Download, FilePlus2, Maximize2, RotateCcw, RotateCw, Scissors, SquarePlus, Trash2 } from 'lucide-react';
import usePdfDocument from './usePdfDocument';
import Dialog from '../image/Dialog';

/** A small picture of one page, drawn only when it scrolls into view. */
export function Thumb({ file, index, turn = 0, side = 260 }) {
  const { doc } = usePdfDocument(file);
  const holder = useRef(null);
  const [src, setSrc] = useState('');
  useEffect(() => {
    if (!doc) return undefined;
    let stopped = false;
    const watcher = new IntersectionObserver(async (entries) => {
      if (!entries.some((e) => e.isIntersecting)) return;
      watcher.disconnect();
      try {
        const { renderPage } = await import('../../utils/pdf/reader');
        const page = await doc.getPage(index + 1);
        const view = page.getViewport({ scale: 1 });
        const canvas = await renderPage(page, side / Math.max(view.width, view.height));
        if (!stopped) setSrc(canvas.toDataURL('image/jpeg', 0.85));
      } catch {
        // the file was closed while this page was being drawn
      }
    }, { rootMargin: '300px' });
    watcher.observe(holder.current);
    return () => {
      stopped = true;
      watcher.disconnect();
    };
  }, [doc, index, side]);
  return <span ref={holder} className="pt-thumb">{src ? <img src={src} alt="" draggable={false} style={{ transform: `rotate(${turn}deg)${turn % 180 ? ' scale(0.75)' : ''}` }} /> : <i className="ui-skeleton" />}</span>;
}

const PART_COLOURS = 6;
let made = 0;
const newKey = () => `n${(made += 1)}`;
export const plainOrder = (pages) => Array.from({ length: pages }, (_, index) => ({ key: `p${index}`, index, turn: 0 }));

/** Arrange pages: drag one or several, or use the buttons. */
export function OrganizeGrid({ file, order, onOrder, onSaveSome, onError, busy }) {
  const [chosen, setChosen] = useState([]);
  const [last, setLast] = useState(null);
  const [drag, setDrag] = useState(null); // keys being moved
  const [gap, setGap] = useState(-1); // where they would land
  const [big, setBig] = useState(null);
  const picker = useRef(null);
  const marked = useMemo(() => order.filter((p) => chosen.includes(p.key)), [order, chosen]);
  const some = marked.length > 0;

  const choose = (e, i) => {
    const { key } = order[i];
    if (e.shiftKey && last !== null) {
      const range = order.slice(Math.min(last, i), Math.max(last, i) + 1).map((p) => p.key);
      setChosen((c) => [...new Set([...c, ...range])]);
    } else setChosen((c) => (c.includes(key) ? c.filter((k) => k !== key) : [...c, key]));
    setLast(i);
  };
  const moveTo = (keys, at) => {
    const before = order.slice(0, at).filter((p) => !keys.includes(p.key));
    const after = order.slice(at).filter((p) => !keys.includes(p.key));
    onOrder([...before, ...order.filter((p) => keys.includes(p.key)), ...after]);
  };
  const turn = (keys, by) => onOrder(order.map((p) => (keys.includes(p.key) && !p.blank ? { ...p, turn: (p.turn + by + 360) % 360 } : p)));
  const remove = (keys) => {
    if (keys.length === order.length) onError('Keep at least one page.');
    else onOrder(order.filter((p) => !keys.includes(p.key)));
  };
  const copy = (keys) => onOrder(order.flatMap((p) => (keys.includes(p.key) ? [p, { ...p, key: newKey() }] : [p])));
  const insertAt = some ? order.indexOf(marked[marked.length - 1]) + 1 : order.length;
  const insert = (pages) => onOrder([...order.slice(0, insertAt), ...pages, ...order.slice(insertAt)]);
  const addFile = async (chosenFile) => {
    try {
      const { openPdf, closePdf } = await import('../../utils/pdf/reader');
      const doc = await openPdf(await chosenFile.arrayBuffer());
      const count = doc.numPages;
      closePdf(doc);
      insert(Array.from({ length: count }, (_, index) => ({ key: newKey(), index, turn: 0, file: chosenFile })));
    } catch (err) {
      onError(err.message);
    }
  };
  const pick = (test) => setChosen(order.filter((_, i) => test(i)).map((p) => p.key));
  const keys = marked.map((p) => p.key);

  return (
    <div className="pt-grid-wrap">
      <div className="pt-gridbar" role="toolbar" aria-label="Pages">
        {some ? (
          <>
            <strong>{marked.length} chosen</strong>
            <button type="button" className="secondary" onClick={() => turn(keys, -90)}><RotateCcw size={14} /> Left</button>
            <button type="button" className="secondary" onClick={() => turn(keys, 90)}><RotateCw size={14} /> Right</button>
            <button type="button" className="secondary" onClick={() => copy(keys)}><Copy size={14} /> Copy</button>
            <button type="button" className="secondary" onClick={() => { remove(keys); setChosen([]); }}><Trash2 size={14} /> Remove</button>
            <button type="button" className="secondary" disabled={busy} onClick={() => onSaveSome(marked)}><Download size={14} /> Save only these</button>
            <button type="button" className="it-link" onClick={() => setChosen([])}>Clear</button>
          </>
        ) : (
          <>
            <span>Drag pages to move them. Click to choose several.</span>
            <button type="button" className="it-link" onClick={() => pick(() => true)}>All</button>
            <button type="button" className="it-link" onClick={() => pick((i) => i % 2 === 0)}>Odd</button>
            <button type="button" className="it-link" onClick={() => pick((i) => i % 2 === 1)}>Even</button>
          </>
        )}
        <span className="pt-gridbar__end">
          <button type="button" className="secondary" title={some ? 'After the chosen pages' : 'At the end'} onClick={() => insert([{ key: newKey(), blank: true, turn: 0 }])}><SquarePlus size={14} /> Blank page</button>
          <button type="button" className="secondary" title={some ? 'After the chosen pages' : 'At the end'} onClick={() => picker.current.click()}><FilePlus2 size={14} /> Pages from a PDF</button>
          <input ref={picker} type="file" hidden data-no-drop accept=".pdf,application/pdf" aria-label="PDF to take pages from" onChange={(e) => { const [f] = e.target.files; e.target.value = ''; if (f) addFile(f); }} />
        </span>
      </div>
      <div
        className="pt-grid"
        onDragOver={(e) => { if (drag) e.preventDefault(); }}
        onDrop={(e) => {
          if (!drag) return;
          e.preventDefault();
          e.stopPropagation();
          if (gap >= 0) moveTo(drag, gap);
          setDrag(null);
          setGap(-1);
        }}
      >
        {order.map((p, i) => {
          const label = p.blank ? 'Blank page' : p.file ? `${p.index + 1} of ${p.file.name}` : `Page ${p.index + 1}`;
          const on = chosen.includes(p.key);
          return (
            <div
              key={p.key}
              className={`pt-page ${on ? 'is-on' : ''} ${drag?.includes(p.key) ? 'is-moving' : ''} ${drag && gap === i ? 'is-before' : ''} ${drag && gap === i + 1 && i === order.length - 1 ? 'is-after' : ''}`}
              draggable
              onDragStart={(e) => {
                setDrag(on ? keys : [p.key]);
                e.dataTransfer.effectAllowed = 'move';
                e.dataTransfer.setData('text/plain', label);
              }}
              onDragOver={(e) => {
                if (!drag) return;
                e.preventDefault();
                const box = e.currentTarget.getBoundingClientRect();
                setGap(e.clientX > box.left + box.width / 2 ? i + 1 : i);
              }}
              onDragEnd={() => { setDrag(null); setGap(-1); }}
            >
              <button type="button" className="pt-page__face" aria-pressed={on} aria-label={`${label}, place ${i + 1}`} onClick={(e) => choose(e, i)}>
                {p.blank ? <span className="pt-thumb"><i className="pt-blank" /></span> : <Thumb file={p.file || file} index={p.index} turn={p.turn} />}
                <span className="pt-page__name" title={label}>{label}</span>
              </button>
              <div className="pt-page__tools">
                <button type="button" title="Move earlier" aria-label={`Move ${label} earlier`} disabled={i === 0} onClick={() => moveTo([p.key], i - 1)}><ArrowLeft size={13} /></button>
                <button type="button" title="Turn right" aria-label={`Turn ${label}`} disabled={p.blank} onClick={() => turn([p.key], 90)}><RotateCw size={13} /></button>
                <button type="button" title="See it large" aria-label={`See ${label} large`} disabled={p.blank} onClick={() => setBig({ ...p, label })}><Maximize2 size={13} /></button>
                <button type="button" title="Remove" aria-label={`Remove ${label}`} onClick={() => remove([p.key])}><Trash2 size={13} /></button>
                <button type="button" title="Move later" aria-label={`Move ${label} later`} disabled={i === order.length - 1} onClick={() => moveTo([p.key], i + 2)}><ArrowRight size={13} /></button>
              </div>
            </div>
          );
        })}
      </div>
      {big && <Dialog wide title={big.label} onClose={() => setBig(null)}><div className="pt-big"><Thumb file={big.file || file} index={big.index} turn={big.turn} side={1400} /></div></Dialog>}
    </div>
  );
}

/** Click pages to mark them for removal. */
export function RemoveGrid({ file, pages, marked, onToggle }) {
  return (
    <div className="pt-grid-wrap">
      <div className="pt-grid">
        {Array.from({ length: pages }, (_, i) => {
          const on = marked.includes(i);
          return (
            <div key={i} className={`pt-page ${on ? 'is-gone' : ''}`}>
              <button type="button" className="pt-page__face" aria-pressed={on} aria-label={`Page ${i + 1}${on ? ', will be removed' : ''}`} onClick={() => onToggle(i)}>
                <Thumb file={file} index={i} />
                <span className="pt-page__name">{on ? <><Trash2 size={12} /> Page {i + 1}</> : `Page ${i + 1}`}</span>
              </button>
            </div>
          );
        })}
      </div>
    </div>
  );
}

/** Shows which pages go into which file. With `onCut`, clicking a page starts or ends a file there. */
export function SplitGrid({ file, pages, parts, onCut }) {
  const partOf = new Map();
  parts.forEach((part, n) => part.pages.forEach((p) => { if (!partOf.has(p)) partOf.set(p, n); }));
  return (
    <div className="pt-grid-wrap">
      <div className="pt-grid">
        {Array.from({ length: pages }, (_, i) => {
          const n = partOf.get(i);
          const first = n !== undefined && parts[n].pages[0] === i;
          const face = (
            <>
              <Thumb file={file} index={i} />
              <span className="pt-page__name">Page {i + 1}</span>
              {first && <span className="pt-page__part" title={parts[n].name}>{onCut && i > 0 && <Scissors size={11} />}{parts[n].named ? parts[n].name : `File ${n + 1}`}</span>}
            </>
          );
          return (
            <div key={i} className={`pt-page ${n === undefined ? 'is-left-out' : `is-part is-part-${n % PART_COLOURS}`}`}>
              {onCut && i > 0
                ? <button type="button" className="pt-page__face" aria-pressed={first} aria-label={`Page ${i + 1}. ${first ? 'A file starts here. Click to join it to the one before' : 'Click to start a new file here'}`} onClick={() => onCut(i)}>{face}</button>
                : <div className="pt-page__face">{face}</div>}
            </div>
          );
        })}
      </div>
    </div>
  );
}
