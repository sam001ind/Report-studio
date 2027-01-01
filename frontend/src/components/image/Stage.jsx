import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { clamp, context } from '../../utils/image/canvas';

/** Shows a canvas as large as the space allows, times `zoom`. Children are laid over the picture. */
export default function Stage({ canvas, zoom, onZoom, label, children }) {
  const holder = useRef(null);
  const view = useRef(null);
  const [space, setSpace] = useState({ w: 0, h: 0 });

  useLayoutEffect(() => {
    const el = holder.current;
    const measure = () => setSpace({ w: el.clientWidth, h: el.clientHeight });
    measure();
    const watch = new ResizeObserver(measure);
    watch.observe(el);
    return () => watch.disconnect();
  }, []);

  useLayoutEffect(() => {
    const el = view.current;
    if (!el || !canvas) return;
    el.width = canvas.width;
    el.height = canvas.height;
    context(el).drawImage(canvas, 0, 0);
  }, [canvas]);

  // Pinch on a trackpad, or Ctrl/Cmd and the wheel. React's own wheel handler cannot stop the page from zooming.
  useEffect(() => {
    const el = holder.current;
    const onWheel = (e) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      onZoom((z) => clamp(z * Math.exp(-e.deltaY / 250), 0.5, 8));
    };
    el.addEventListener('wheel', onWheel, { passive: false });
    return () => el.removeEventListener('wheel', onWheel);
  }, [onZoom]);

  const fit = canvas && space.w ? Math.min((space.w - 40) / canvas.width, (space.h - 40) / canvas.height, Math.max(1, 420 / Math.max(canvas.width, canvas.height))) : 0;
  const scale = Math.max(0.001, fit) * zoom;
  return (
    <div className="it-stage" ref={holder}>
      {canvas && fit > 0 && (
        <div className="it-picture og-checkerboard" style={{ width: canvas.width * scale, height: canvas.height * scale }}>
          <canvas ref={view} role="img" aria-label={label} />
          {children}
        </div>
      )}
    </div>
  );
}

/** Reports pointer moves over the picture as parts of it (0 to 1). onDown returns what onDrag receives as `start`. */
export const Surface = ({ onDown, onDrag, onUp, onHover, cursor = 'crosshair', children }) => {
  const start = useRef(null);
  const point = (e) => {
    const box = e.currentTarget.getBoundingClientRect();
    return { x: (e.clientX - box.left) / box.width, y: (e.clientY - box.top) / box.height };
  };
  return (
    <div
      className="it-surface"
      style={{ cursor }}
      onMouseDown={(e) => { if (e.target === e.currentTarget) e.preventDefault(); }} // a text box that opens on this click keeps the keyboard
      onPointerDown={(e) => {
        if (e.button) return;
        e.currentTarget.setPointerCapture(e.pointerId);
        const p = point(e);
        start.current = { p, state: onDown?.(p) };
      }}
      onPointerMove={(e) => {
        const p = point(e);
        onHover?.(p);
        if (start.current) onDrag?.(p, start.current.p, start.current.state);
      }}
      onPointerUp={() => { if (start.current) onUp?.(); start.current = null; }}
      onPointerCancel={() => { start.current = null; }}
      onPointerLeave={() => onHover?.(null)}
    >
      {children}
    </div>
  );
};

const HANDLES = [[0, 0], [0.5, 0], [1, 0], [1, 0.5], [1, 1], [0.5, 1], [0, 1], [0, 0.5]];
const CURSORS = ['nwse', 'ns', 'nesw', 'ew', 'nwse', 'ns', 'nesw', 'ew'];

/** A box from one corner to the pointer. `ratio` is width ÷ height in parts of the picture, 0 for free. */
export const boxBetween = (a, b, ratio = 0) => {
  const p = { x: clamp(b.x, 0, 1), y: clamp(b.y, 0, 1) };
  const s = { x: clamp(a.x, 0, 1), y: clamp(a.y, 0, 1) };
  let w = Math.abs(p.x - s.x);
  let h = Math.abs(p.y - s.y);
  const left = p.x < s.x;
  const up = p.y < s.y;
  if (ratio) {
    w = Math.max(w, h * ratio);
    w = Math.min(w, left ? s.x : 1 - s.x, (up ? s.y : 1 - s.y) * ratio);
    h = w / ratio;
  }
  return { x: left ? s.x - w : s.x, y: up ? s.y - h : s.y, w, h };
};

const SMALLEST = 0.01;

/** Move by dragging inside, resize from the dots, nudge with the arrow keys. A `quiet` box hides its dots until it is chosen. */
export const Box = ({ box, onChange, ratio = 0, kind = 'area', label, free = false, quiet = false, onChoose, onRemove, children }) => {
  const drag = useRef(null);
  const moved = (x, y) => ({ ...box, x: free ? clamp(x, -box.w / 2, 1 - box.w / 2) : clamp(x, 0, 1 - box.w), y: free ? clamp(y, -box.h / 2, 1 - box.h / 2) : clamp(y, 0, 1 - box.h) });
  const begin = (e, handle) => {
    if (e.button) return;
    e.stopPropagation();
    onChoose?.();
    const area = e.currentTarget.closest('.it-picture').getBoundingClientRect();
    e.currentTarget.setPointerCapture(e.pointerId);
    drag.current = { handle, area, x: e.clientX, y: e.clientY, box };
  };
  const go = (e) => {
    const d = drag.current;
    if (!d) return;
    e.stopPropagation();
    const dx = (e.clientX - d.x) / d.area.width;
    const dy = (e.clientY - d.y) / d.area.height;
    if (!d.handle) {
      const limit = (v, size) => (free ? clamp(v, -size / 2, 1 - size / 2) : clamp(v, 0, 1 - size));
      onChange({ ...d.box, x: limit(d.box.x + dx, d.box.w), y: limit(d.box.y + dy, d.box.h) });
      return;
    }
    const [hx, hy] = d.handle;
    const b = d.box;
    if (hx !== 0.5 && hy !== 0.5) {
      const fixed = { x: hx ? b.x : b.x + b.w, y: hy ? b.y : b.y + b.h };
      const next = boxBetween(fixed, { x: (hx ? b.x + b.w : b.x) + dx, y: (hy ? b.y + b.h : b.y) + dy }, ratio);
      if (next.w >= SMALLEST && next.h >= SMALLEST) onChange({ ...b, ...next });
      return;
    }
    let { x, y, w, h } = b;
    if (hx === 1) w = clamp(b.w + dx, SMALLEST, 1 - b.x);
    if (hx === 0) { x = clamp(b.x + dx, 0, b.x + b.w - SMALLEST); w = b.x + b.w - x; }
    if (hy === 1) h = clamp(b.h + dy, SMALLEST, 1 - b.y);
    if (hy === 0) { y = clamp(b.y + dy, 0, b.y + b.h - SMALLEST); h = b.y + b.h - y; }
    onChange({ ...b, x, y, w, h });
  };
  const end = () => { drag.current = null; };
  const onKeyDown = (e) => {
    const by = e.shiftKey ? 0.05 : 0.005;
    const move = { ArrowLeft: [-by, 0], ArrowRight: [by, 0], ArrowUp: [0, -by], ArrowDown: [0, by] }[e.key];
    if (move) {
      e.preventDefault();
      onChange(moved(box.x + move[0], box.y + move[1]));
    } else if (onRemove && (e.key === 'Delete' || e.key === 'Backspace')) {
      e.preventDefault();
      onRemove();
    }
  };
  return (
    <div
      className={`it-box is-${kind} ${quiet ? 'is-quiet' : ''}`}
      onFocus={onChoose}
      role="group"
      aria-label={`${label}. Arrow keys move it.`}
      tabIndex={0}
      style={{ left: `${box.x * 100}%`, top: `${box.y * 100}%`, width: `${box.w * 100}%`, height: `${box.h * 100}%` }}
      onPointerDown={(e) => begin(e, null)}
      onPointerMove={go}
      onPointerUp={end}
      onPointerCancel={end}
      onKeyDown={onKeyDown}
    >
      {children}
      {!quiet && HANDLES.map(([x, y], i) => ((ratio && (x === 0.5 || y === 0.5)) ? null : (
        <i key={`${x}-${y}`} style={{ left: `${x * 100}%`, top: `${y * 100}%`, cursor: `${CURSORS[i]}-resize` }} onPointerDown={(e) => begin(e, [x, y])} onPointerMove={go} onPointerUp={end} onPointerCancel={end} />
      )))}
      {onRemove && !quiet && <button type="button" aria-label={`Remove ${label}`} onPointerDown={(e) => e.stopPropagation()} onClick={onRemove}>×</button>}
    </div>
  );
};

const CORNER_NAMES = ['top left', 'top right', 'bottom right', 'bottom left'];

/** Four dots to put on the corners of a page. */
export const Corners = ({ corners, onChange }) => {
  const dragging = useRef(-1);
  const put = (i, x, y) => onChange(corners.map((c, k) => (k === i ? [clamp(x, 0, 1), clamp(y, 0, 1)] : c)));
  return (
    <>
      <svg className="it-corners" viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden="true">
        <path d={`M0 0H100V100H0Z M${corners.map(([x, y]) => `${x * 100} ${y * 100}`).join('L')}Z`} fillRule="evenodd" />
        <polygon points={corners.map(([x, y]) => `${x * 100},${y * 100}`).join(' ')} />
      </svg>
      {corners.map(([x, y], i) => (
        <button
          key={CORNER_NAMES[i]}
          type="button"
          className="it-corner"
          aria-label={`Page corner, ${CORNER_NAMES[i]}. Arrow keys move it.`}
          style={{ left: `${x * 100}%`, top: `${y * 100}%` }}
          onPointerDown={(e) => { e.currentTarget.setPointerCapture(e.pointerId); dragging.current = i; }}
          onPointerMove={(e) => {
            if (dragging.current !== i) return;
            const area = e.currentTarget.closest('.it-picture').getBoundingClientRect();
            put(i, (e.clientX - area.left) / area.width, (e.clientY - area.top) / area.height);
          }}
          onPointerUp={() => { dragging.current = -1; }}
          onKeyDown={(e) => {
            const move = { ArrowLeft: [-0.005, 0], ArrowRight: [0.005, 0], ArrowUp: [0, -0.005], ArrowDown: [0, 0.005] }[e.key];
            if (!move) return;
            e.preventDefault();
            put(i, x + move[0], y + move[1]);
          }}
        />
      ))}
    </>
  );
};
