import { useEffect, useRef, useState } from 'react';
import { getStroke } from 'perfect-freehand';
import { Camera, Download, Eraser, FileCheck2, PenLine, Stamp, Type, Undo2 } from 'lucide-react';
import dancing from '@fontsource/dancing-script/files/dancing-script-latin-400-normal.woff2?url';
import vibes from '@fontsource/great-vibes/files/great-vibes-latin-400-normal.woff2?url';
import caveat from '@fontsource/caveat/files/caveat-latin-400-normal.woff2?url';
import chilanka from '@fontsource/chilanka/files/chilanka-malayalam-400-normal.woff2?url';
import chilankaLatin from '@fontsource/chilanka/files/chilanka-latin-400-normal.woff2?url';
import { context, makeCanvas, pixelsOf, cropCanvas } from '../../utils/image/canvas';
import { INK_COLORS, inkBounds } from '../../utils/image/signature';
import { Choice, Field, Note, Range, Swatches } from './controls';

const PAD = { w: 1000, h: 380 };
const FONTS = [
  { id: 'Sign Vibes', name: 'Formal', files: [[vibes]] },
  { id: 'Sign Dancing', name: 'Flowing', files: [[dancing]] },
  { id: 'Sign Caveat', name: 'Quick', files: [[caveat]] },
  { id: 'Sign Chilanka', name: 'മലയാളം', files: [[chilanka, 'U+0D00-0D7F, U+200C-200D, U+25CC'], [chilankaLatin, 'U+0000-00FF']] }
];

let fontsReady;
const loadFonts = () => {
  fontsReady ||= Promise.all(FONTS.flatMap(({ id, files }) => files.map(async ([url, range]) => {
    const face = new FontFace(id, `url(${new URL(url, document.baseURI).href})`, range ? { unicodeRange: range } : {});
    document.fonts.add(await face.load());
  })));
  return fontsReady;
};

const outline = (stroke, width) => {
  const points = getStroke(stroke.points, { size: width, thinning: 0.62, smoothing: 0.6, streamline: 0.45, simulatePressure: !stroke.pen, last: true });
  if (!points.length) return '';
  const mid = (a, b) => `${((a[0] + b[0]) / 2).toFixed(2)} ${((a[1] + b[1]) / 2).toFixed(2)}`;
  return `M${mid(points[0], points[1] || points[0])}${points.map((p, i) => {
    const next = points[(i + 1) % points.length];
    return `Q${p[0].toFixed(2)} ${p[1].toFixed(2)} ${mid(p, next)}`;
  }).join('')}Z`;
};

const trimmedCanvas = (canvas) => {
  const box = inkBounds(pixelsOf(canvas), 14);
  return box && cropCanvas(canvas, box.x, box.y, box.w, box.h);
};

/** Make a signature by drawing, typing, or from a photo of one on paper. */
export default function SignatureStudio({ onUse, onSave, onPhoto, onCamera, useLabel }) {
  const [way, setWay] = useState('draw');
  const [strokes, setStrokes] = useState([]);
  const [width, setWidth] = useState(9);
  const [ink, setInk] = useState(INK_COLORS.blue);
  const [text, setText] = useState('');
  const [font, setFont] = useState(FONTS[0].id);
  const [ready, setReady] = useState(false);
  const pad = useRef(null);
  const drawing = useRef(false);

  useEffect(() => {
    if (way !== 'type' || ready) return undefined;
    let stopped = false;
    loadFonts().then(() => { if (!stopped) setReady(true); }).catch(() => { if (!stopped) setReady(true); });
    return () => { stopped = true; };
  }, [way, ready]);

  const at = (e) => {
    const box = pad.current.getBoundingClientRect();
    return [((e.clientX - box.left) / box.width) * PAD.w, ((e.clientY - box.top) / box.height) * PAD.h, e.pressure || 0.5];
  };
  const begin = (e) => {
    if (e.button) return;
    e.preventDefault();
    pad.current.setPointerCapture(e.pointerId);
    drawing.current = true;
    const point = at(e);
    setStrokes((list) => [...list, { pen: e.pointerType === 'pen', points: [point] }]);
  };
  const go = (e) => {
    if (!drawing.current) return;
    const native = e.nativeEvent.getCoalescedEvents?.() || [];
    const points = (native.length ? native : [e.nativeEvent]).map(at);
    setStrokes((list) => [...list.slice(0, -1), { ...list[list.length - 1], points: [...list[list.length - 1].points, ...points] }]);
  };
  const end = () => { drawing.current = false; };

  const empty = way === 'draw' ? !strokes.length : !text.trim();
  const paths = way === 'draw' ? strokes.map((s) => outline(s, width)) : [];

  const build = () => {
    if (way === 'draw') {
      const canvas = makeCanvas(PAD.w * 2, PAD.h * 2);
      const ctx = context(canvas);
      ctx.scale(2, 2);
      ctx.fillStyle = ink;
      paths.forEach((d) => ctx.fill(new Path2D(d)));
      return trimmedCanvas(canvas);
    }
    const size = 220;
    const measure = context(makeCanvas(1, 1));
    measure.font = `${size}px "${font}"`;
    const canvas = makeCanvas(Math.min(8000, measure.measureText(text).width + size), size * 2.4);
    const ctx = context(canvas);
    ctx.font = `${size}px "${font}"`;
    ctx.fillStyle = ink;
    ctx.textBaseline = 'middle';
    ctx.fillText(text, size / 2, canvas.height / 2, canvas.width - size);
    return trimmedCanvas(canvas);
  };

  const saveSvg = () => {
    const points = strokes.flatMap((s) => s.points);
    const [xs, ys] = [points.map((p) => p[0]), points.map((p) => p[1])];
    const [x, y] = [Math.min(...xs) - width, Math.min(...ys) - width];
    const [w, h] = [Math.max(...xs) + width - x, Math.max(...ys) + width - y];
    onSave(new Blob([`<svg xmlns="http://www.w3.org/2000/svg" viewBox="${[x, y, w, h].map((v) => v.toFixed(1)).join(' ')}" fill="${ink}">${paths.map((d) => `<path d="${d}"/>`).join('')}</svg>`], { type: 'image/svg+xml' }), 'signature.svg');
  };
  const savePng = () => build()?.toBlob((blob) => blob && onSave(blob, 'signature.png'), 'image/png');
  const use = (where) => {
    const canvas = build();
    if (canvas) onUse(canvas, where);
  };

  return (
    <>
      <main className="it-main">
        <div className="it-sign">
          {way === 'draw' && (
            <>
              <div className="it-pad">
                <svg
                  ref={pad}
                  viewBox={`0 0 ${PAD.w} ${PAD.h}`}
                  role="img"
                  aria-label="Signature pad. Draw here with a mouse, finger or pen."
                  onPointerDown={begin}
                  onPointerMove={go}
                  onPointerUp={end}
                  onPointerCancel={end}
                >
                  <line x1="70" x2={PAD.w - 70} y1={PAD.h * 0.76} y2={PAD.h * 0.76} />
                  {paths.map((d, i) => <path key={i} d={d} fill={ink} />)}
                </svg>
                {empty && <p>Sign here with your mouse, finger or pen</p>}
              </div>
              <div className="it-pad__tools">
                <button type="button" className="secondary" disabled={empty} onClick={() => setStrokes((l) => l.slice(0, -1))}><Undo2 size={14} /> Undo last stroke</button>
                <button type="button" className="secondary" disabled={empty} onClick={() => setStrokes([])}><Eraser size={14} /> Clear</button>
              </div>
            </>
          )}
          {way === 'type' && (
            <div className="it-pad is-typed">
              <p style={{ fontFamily: ready ? `"${font}"` : 'inherit', color: ink }}>{text || 'Your name'}</p>
            </div>
          )}
          {way === 'photo' && (
            <div className="it-pad is-photo">
              <h2>Sign on white paper, then photograph or scan it</h2>
              <p>The paper, shadows and dust are taken away, so only the ink is left. This gives the most natural signature.</p>
              <div className="it-row">
                <button type="button" onClick={onPhoto}>Choose a picture</button>
                {onCamera && <button type="button" className="secondary" onClick={onCamera}><Camera size={14} /> Use the camera</button>}
              </div>
            </div>
          )}
        </div>
      </main>
      <aside className="it-panel" aria-label="Signature settings">
        <div className="it-panel__body">
          <h2>Signature studio</h2>
          <Choice label="How to make it" value={way} onChange={setWay} columns={3} options={[['draw', <><PenLine size={14} key="i" /> Draw</>], ['type', <><Type size={14} key="i" /> Type</>], ['photo', <><Camera size={14} key="i" /> Photo</>]]} />
          {way === 'type' && (
            <>
              <Field label="Name"><input type="text" value={text} placeholder="Your name" onChange={(e) => setText(e.target.value)} /></Field>
              <Choice label="Style" value={font} onChange={setFont} columns={2} options={FONTS.map((f) => [f.id, f.name])} />
              <Note tone="warning">Many exam forms do not accept a typed signature. Draw it or use a photo for those.</Note>
            </>
          )}
          {way !== 'photo' && <Swatches label="Ink" value={ink} onChange={setInk} options={[[INK_COLORS.blue, 'Blue'], [INK_COLORS.black, 'Black']]} />}
          {way === 'draw' && <Range label="Pen width" value={width} min={3} max={24} onChange={setWidth} />}
        </div>
        {way !== 'photo' && (
          <div className="it-panel__foot">
            {useLabel ? <button type="button" disabled={empty} onClick={() => use()}><FileCheck2 size={15} /> {useLabel}</button> : (
              <>
                <button type="button" disabled={empty} onClick={savePng}><Download size={15} /> Download PNG, no background</button>
                {way === 'draw' && <button type="button" className="secondary" disabled={empty} onClick={saveSvg}>Download SVG, sharp at any size</button>}
                <button type="button" className="secondary" disabled={empty} onClick={() => use('form')}><FileCheck2 size={15} /> Fit to a form&apos;s size</button>
                <button type="button" className="secondary" disabled={empty} onClick={() => use('place')}><Stamp size={15} /> Put it on a picture</button>
              </>
            )}
          </div>
        )}
      </aside>
    </>
  );
}
