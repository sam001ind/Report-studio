import { useEffect, useState } from 'react';
import { ArrowLeft, ArrowRight, FileSpreadsheet, FileText, Plus, Presentation, X } from 'lucide-react';
import usePdfDocument from './usePdfDocument';
import { Thumb } from './PdfPageGrid';
import { sizeText } from '../../utils/image/encode';

const isPdf = (file) => /\.pdf$/i.test(file.name) || file.type === 'application/pdf';
const OTHER = [[/\.(xls[xm]?|csv)$/i, FileSpreadsheet], [/\.pptx$/i, Presentation]];

function Picture({ file }) {
  const [url, setUrl] = useState('');
  useEffect(() => {
    const made = URL.createObjectURL(file);
    setUrl(made);
    return () => URL.revokeObjectURL(made);
  }, [file]);
  return <span className="pt-thumb">{url && <img src={url} alt="" draggable={false} />}</span>;
}

/** What a file looks like: its first page, the picture itself, or a sign for its kind. */
export function FileFace({ file }) {
  if (isPdf(file)) return <Thumb file={file} index={0} />;
  if (file.type.startsWith('image/')) return <Picture file={file} />;
  const Icon = OTHER.find(([test]) => test.test(file.name))?.[1] || FileText;
  return <span className="pt-thumb"><Icon size={46} strokeWidth={1.2} /></span>;
}

const Facts = ({ file }) => {
  const { doc, error } = usePdfDocument(isPdf(file) ? file : null);
  return <small className={error ? 'is-bad' : ''} title={error}>{error ? 'Cannot be opened' : <>{doc && `${doc.numPages} page${doc.numPages === 1 ? '' : 's'}, `}{sizeText(file.size)}</>}</small>;
};

/** The open files as cards. With `onMove` they can be dragged into order. */
export default function FileBoard({ docs, onMove, onRemove, onAdd, addLabel }) {
  const [drag, setDrag] = useState(-1);
  const [over, setOver] = useState(-1);
  return (
    <div className="pt-grid-wrap">
      <div className="pt-grid is-files">
        {docs.map(({ id, file }, i) => (
          <div
            key={id}
            className={`pt-page ${drag === i ? 'is-moving' : ''} ${drag >= 0 && over === i && drag !== i ? (drag < i ? 'is-after' : 'is-before') : ''}`}
            draggable={Boolean(onMove)}
            onDragStart={(e) => { setDrag(i); e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/plain', file.name); }}
            onDragOver={(e) => { if (drag >= 0) { e.preventDefault(); setOver(i); } }}
            onDrop={(e) => {
              if (drag < 0) return;
              e.preventDefault();
              e.stopPropagation();
              if (drag !== i) onMove(drag, i);
              setDrag(-1);
            }}
            onDragEnd={() => { setDrag(-1); setOver(-1); }}
          >
            <div className="pt-page__face">
              {onMove && <b className="pt-page__order">{i + 1}</b>}
              <FileFace file={file} />
              <span className="pt-page__name" title={file.name}>{file.name}</span>
              <Facts file={file} />
            </div>
            <div className="pt-page__tools">
              {onMove && <button type="button" aria-label={`Move ${file.name} earlier`} title="Move earlier" disabled={i === 0} onClick={() => onMove(i, i - 1)}><ArrowLeft size={13} /></button>}
              <button type="button" aria-label={`Close ${file.name}`} title="Close" onClick={() => onRemove(id)}><X size={13} /></button>
              {onMove && <button type="button" aria-label={`Move ${file.name} later`} title="Move later" disabled={i === docs.length - 1} onClick={() => onMove(i, i + 1)}><ArrowRight size={13} /></button>}
            </div>
          </div>
        ))}
        {onAdd && <button type="button" className="pt-add" onClick={onAdd}><Plus size={22} />{addLabel}</button>}
      </div>
    </div>
  );
}
