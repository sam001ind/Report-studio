/** What can be done on the page itself: placed items, black boxes, the crop frame and form boxes. */
import { useEffect, useRef, useState } from 'react';
import { Box, Surface, boxBetween } from '../image/Stage';
import { clamp, context, shrinkToFit } from '../../utils/image/canvas';
import { FIRST_LINE, FONT, LINE_HEIGHT, fitText, isOnPage, placeOn } from '../../utils/pdf/items';

const Picture = ({ canvas, opacity }) => {
  const ref = useRef(null);
  useEffect(() => {
    const small = shrinkToFit(canvas, 900);
    ref.current.width = small.width;
    ref.current.height = small.height;
    context(ref.current).drawImage(small, 0, 0);
  }, [canvas]);
  return <canvas ref={ref} aria-hidden="true" style={{ opacity }} />;
};

/** An item drawn in points, so it looks the same at any zoom and matches the saved file. */
const Drawn = ({ item }) => {
  const [w, h] = [item.w * item.pageW, item.h * item.pageH];
  const opacity = (item.opacity ?? 100) / 100;
  if (item.type === 'image') return <Picture canvas={item.canvas} opacity={opacity} />;
  const line = { fill: 'none', stroke: item.color, strokeWidth: item.thick || 2, strokeLinecap: 'round', strokeLinejoin: 'round' };
  const path = (points) => `M${(points.length > 1 ? points : [points[0], points[0]]).map(([x, y]) => `${x * w} ${y * h}`).join('L')}`;
  return (
    <svg className="pt-item" viewBox={`0 0 ${w} ${h}`} preserveAspectRatio="none" aria-hidden="true" style={{ opacity: item.type === 'highlight' ? 1 : opacity, mixBlendMode: item.type === 'highlight' ? 'multiply' : undefined }}>
      {item.type === 'text' && item.text.split('\n').map((t, i) => <text key={i} x="0" y={(FIRST_LINE + i * LINE_HEIGHT) * item.size} fontSize={item.size} fontFamily={FONT} fontWeight={item.bold ? 700 : 400} fill={item.color} xmlSpace="preserve">{t}</text>)}
      {item.type === 'pen' && <path d={path(item.points)} {...line} />}
      {item.type === 'tick' && <path d={path([[0.05, 0.55], [0.38, 0.9], [0.95, 0.1]])} {...line} />}
      {item.type === 'cross' && <path d={`${path([[0.1, 0.1], [0.9, 0.9]])}${path([[0.9, 0.1], [0.1, 0.9]])}`} {...line} />}
      {(item.type === 'highlight' || item.type === 'cover') && <rect width={w} height={h} fill={item.color} />}
      {item.type === 'box' && <rect x="0" y="0" width={w} height={h} {...line} strokeLinejoin="miter" />}
    </svg>
  );
};

const NAMES = { text: 'Text', image: 'Picture', pen: 'Drawing', tick: 'Tick', cross: 'Cross', highlight: 'Highlight', cover: 'Cover', box: 'Box' };

/**
 * mode: 'choose', or the kind of thing the next click or drag makes. make(kind, box) returns a new item.
 * onItems(items, tag): changes with the same tag in quick succession are one step for Undo.
 */
export function ItemsLayer({ items, page, pages, size, mode, make, chosen, onChoose, onItems, onMade }) {
  const change = (id, patch) => onItems(items.map((it) => (it.id === id ? { ...it, ...patch } : it)), `move-${id}`);
  const sized = ['highlight', 'cover', 'box'].includes(mode);
  return (
    <Surface
      cursor={mode === 'choose' ? 'default' : mode === 'text' ? 'text' : 'crosshair'}
      onDown={(at) => {
        if (mode === 'choose') {
          onChoose(null);
          return null;
        }
        if (sized) return { before: items, item: null };
        const item = make(mode, at);
        onItems([...items, item], `make-${item.id}`);
        if (mode !== 'pen') onMade(item);
        return { before: items, item, points: [[at.x, at.y]] };
      }}
      onDrag={(at, from, start) => {
        if (!start) return;
        if (sized) {
          const box = boxBetween(from, at);
          if (box.w < 0.004 || box.h < 0.002) return;
          start.item = { ...(start.item || make(mode, from)), ...box };
          onItems([...start.before, start.item], `make-${start.item.id}`);
        } else if (mode === 'pen') {
          start.points.push([clamp(at.x, 0, 1), clamp(at.y, 0, 1)]);
          const [xs, ys] = [start.points.map((p) => p[0]), start.points.map((p) => p[1])];
          const box = { x: Math.min(...xs), y: Math.min(...ys) };
          box.w = Math.max(0.004, Math.max(...xs) - box.x);
          box.h = Math.max(0.004, Math.max(...ys) - box.y);
          start.item = { ...start.item, ...box, points: start.points.map(([x, y]) => [(x - box.x) / box.w, (y - box.y) / box.h]) };
          onItems([...start.before, start.item], `make-${start.item.id}`);
        }
      }}
    >
      {items.filter((it) => isOnPage(it, page, pages)).map((it) => {
        const { left, top, w, h } = placeOn(it, size.width, size.height);
        const box = { x: left / size.width, y: top / size.height, w: w / size.width, h: h / size.height };
        const keep = ['text', 'image', 'tick', 'cross'].includes(it.type);
        const drawn = { ...it, ...box, pageW: size.width, pageH: size.height };
        return (
          <div key={it.id} className={`pt-layer ${mode === 'choose' ? '' : 'is-passive'}`}>
            <Box
              kind="item" label={it.type === 'text' ? it.text.slice(0, 40) || 'Text' : NAMES[it.type]} box={box} ratio={keep ? box.w / box.h : 0} quiet={chosen !== it.id}
              onChoose={() => { if (chosen !== it.id) onChoose(it.id); }}
              onRemove={() => { onItems(items.filter((x) => x.id !== it.id)); onChoose(null); }}
              onChange={(next) => {
                const at = { x: next.x, y: next.y, w: next.w, h: next.h, pageW: size.width, pageH: size.height };
                if (it.type === 'text' && Math.abs(next.w - box.w) > 1e-6) {
                  const text = Math.round(clamp(it.size * (next.w / box.w), 4, 200) * 10) / 10;
                  const fitted = fitText({ ...it, ...at, size: text });
                  change(it.id, fitted);
                } else change(it.id, at);
              }}
            >
              <Drawn item={drawn} />
            </Box>
          </div>
        );
      })}
    </Surface>
  );
}

export function RedactLayer({ boxes, found, page, onBoxes }) {
  const [drawing, setDrawing] = useState(false);
  const here = boxes.map((b, i) => ({ ...b, i })).filter((b) => b.page === page);
  return (
    <Surface
      onDown={() => boxes}
      onDrag={(at, from, before) => {
        const box = boxBetween(from, at);
        if (box.w < 0.006 || box.h < 0.003) return;
        setDrawing(true);
        onBoxes([...before, { ...box, page }], `draw-${before.length}`);
      }}
      onUp={() => setDrawing(false)}
    >
      {found.map((b, i) => <div key={i} className="pt-found" style={{ left: `${b.x * 100}%`, top: `${b.y * 100}%`, width: `${b.w * 100}%`, height: `${b.h * 100}%` }} />)}
      {here.map((b) => (
        <Box
          key={b.i} kind="black" label={`black box ${b.i + 1}`} box={b}
          onChange={({ x, y, w, h }) => onBoxes(boxes.map((o, k) => (k === b.i ? { page, x, y, w, h } : o)), `move-${b.i}`)}
          onRemove={drawing ? undefined : () => onBoxes(boxes.filter((_, k) => k !== b.i))}
        />
      ))}
    </Surface>
  );
}

export function CropLayer({ margins, size, onMargins }) {
  const [t, b, l, r] = margins.map((v) => Math.max(0, Number(v) || 0));
  const box = { x: clamp(l / size.width, 0, 0.97), y: clamp(t / size.height, 0, 0.97) };
  box.w = clamp(1 - r / size.width - box.x, 0.03, 1);
  box.h = clamp(1 - b / size.height - box.y, 0.03, 1);
  const put = (n) => onMargins([n.y * size.height, (1 - n.y - n.h) * size.height, n.x * size.width, (1 - n.x - n.w) * size.width].map((v) => Math.max(0, Math.round(v))));
  return (
    <Surface onDrag={(at, from) => { const n = boxBetween(from, at); if (n.w > 0.05 && n.h > 0.05) put(n); }}>
      <Box kind="crop" label="What to keep" box={box} onChange={put} />
    </Surface>
  );
}

/** The form's own boxes, ready to type in. */
export function FormLayer({ pdfPage, fields, values, onValue }) {
  const [spots, setSpots] = useState(null);
  useEffect(() => {
    let stopped = false;
    pdfPage.getAnnotations().then((list) => {
      if (stopped) return;
      const view = pdfPage.getViewport({ scale: 1 });
      setSpots({ pdfPage, list: list.filter((a) => a.subtype === 'Widget' && a.fieldName && !a.radioButton && !a.pushButton).map((a) => {
        const [x1, y1] = view.convertToViewportPoint(a.rect[0], a.rect[1]);
        const [x2, y2] = view.convertToViewportPoint(a.rect[2], a.rect[3]);
        return { id: a.id, name: a.fieldName, x: Math.min(x1, x2) / view.width, y: Math.min(y1, y2) / view.height, w: Math.abs(x1 - x2) / view.width, h: Math.abs(y1 - y2) / view.height };
      }) });
    }, () => {});
    return () => { stopped = true; };
  }, [pdfPage]);
  if (spots?.pdfPage !== pdfPage) return null;
  return (
    <div className="it-surface pt-form">
      {spots.list.map((s) => {
        const field = fields.find((f) => f.name === s.name);
        if (!field || field.type === 'other') return null;
        const value = values[field.name];
        const common = { 'aria-label': field.name, title: field.name, disabled: field.readOnly };
        const put = (e) => onValue(field.name, e.target.value);
        return (
          <div key={s.id} style={{ left: `${s.x * 100}%`, top: `${s.y * 100}%`, width: `${s.w * 100}%`, height: `${s.h * 100}%` }}>
            {field.type === 'check' ? <input type="checkbox" {...common} checked={Boolean(value)} onChange={(e) => onValue(field.name, e.target.checked)} />
              : field.type === 'choice' ? <select {...common} value={value} onChange={put}><option value="">Not chosen</option>{field.options.map((o) => <option key={o}>{o}</option>)}</select>
                : field.type === 'long' ? <textarea {...common} value={value} onChange={put} /> : <input type="text" {...common} value={value} onChange={put} />}
          </div>
        );
      })}
    </div>
  );
}
