import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { fileToCanvas, makeCanvas, context, shrinkToFit } from '../../utils/image/canvas';

const UNDO_PIXELS = 100_000_000; // about 400 MB of undo steps
const ORIGINAL = 'original'; // an undo step that is read from the file again instead of being kept in memory
const pixels = (c) => (c === ORIGINAL ? 0 : c.width * c.height);
let nextId = 1;

const trimmed = (steps) => {
  const kept = [...steps];
  let total = kept.reduce((n, c) => n + pixels(c), 0);
  while (kept.length > 1 && total > UNDO_PIXELS) total -= pixels(kept.shift());
  return kept;
};

const thumbOf = (canvas) => {
  const small = shrinkToFit(canvas, 120);
  const out = makeCanvas(small.width, small.height);
  context(out).drawImage(small, 0, 0);
  return out.toDataURL('image/png');
};

const thumbFromFile = async (file) => {
  try {
    const bitmap = await createImageBitmap(file, { resizeWidth: 120, resizeQuality: 'medium' });
    const out = makeCanvas(bitmap.width, bitmap.height);
    context(out).drawImage(bitmap, 0, 0);
    bitmap.close();
    return out.toDataURL('image/jpeg', 0.7);
  } catch {
    return thumbOf(await fileToCanvas(file)); // SVG, or a browser without resizing
  }
};

/**
 * The open pictures. Only the one on screen, and ones with changes, are held in memory at full size, so a batch of
 * several hundred photos can be opened. Canvases are never drawn on again after they are stored.
 */
export default function usePictures(onError) {
  const [docs, setDocs] = useState([]);
  const [activeId, setActiveId] = useState(null);
  const latest = useRef(docs);
  useEffect(() => { latest.current = docs; }, [docs]);

  const patch = useCallback((id, change) => {
    setDocs((list) => list.map((d) => (d.id === id ? { ...d, ...(typeof change === 'function' ? change(d) : change) } : d)));
  }, []);

  const active = docs.find((d) => d.id === activeId) || null;
  const needsLoad = Boolean(active && !active.original);

  useEffect(() => {
    if (!needsLoad) return undefined;
    let stopped = false;
    const doc = latest.current.find((d) => d.id === activeId);
    if (!doc) return undefined;
    fileToCanvas(doc.file).then((canvas) => {
      if (!stopped) patch(activeId, (d) => ({ original: canvas, canvas: d.canvas || canvas }));
    }).catch((err) => {
      if (stopped) return;
      onError(err.message);
      const rest = latest.current.filter((d) => d.id !== activeId);
      setDocs(rest);
      setActiveId(rest[0]?.id ?? null);
    });
    return () => { stopped = true; };
  }, [activeId, needsLoad, patch, onError]);

  // Small pictures for the strip, made one at a time
  const waiting = docs.find((d) => d.file && !d.thumb)?.id;
  useEffect(() => {
    if (!waiting) return undefined;
    let stopped = false;
    const doc = latest.current.find((d) => d.id === waiting);
    if (!doc) return undefined;
    thumbFromFile(doc.file).catch(() => 'none').then((thumb) => { if (!stopped) patch(waiting, { thumb }); });
    return () => { stopped = true; };
  }, [waiting, patch]);

  /** Lets go of the full-size picture when it can be read from its file again. */
  const select = useCallback((id) => {
    setActiveId(id);
    setDocs((list) => list.map((d) => {
      if (d.id === id || !d.file || !d.original) return d;
      return { ...d, original: null, canvas: d.canvas === d.original ? null : d.canvas, undo: d.undo.map((c) => (c === d.original ? ORIGINAL : c)).slice(-3), redo: [] };
    }));
  }, []);

  const addFiles = useCallback((files) => {
    const added = files.map((file) => ({ id: nextId++, name: file.name, file, size: file.size, type: file.type, canvas: null, original: null, thumb: '', undo: [], redo: [], frames: {} }));
    setDocs((list) => [...list, ...added]);
    if (added.length) select(added[0].id);
    return added;
  }, [select]);

  const addCanvas = useCallback((canvas, name) => {
    const doc = { id: nextId++, name, file: null, size: 0, type: 'image/png', canvas, original: canvas, thumb: thumbOf(canvas), undo: [], redo: [], frames: {} };
    setDocs((list) => [...list, doc]);
    select(doc.id);
    return doc;
  }, [select]);

  const remove = useCallback((id) => {
    const list = latest.current;
    const at = list.findIndex((d) => d.id === id);
    const rest = list.filter((d) => d.id !== id);
    setDocs(rest);
    setActiveId((now) => (now === id ? (rest[Math.min(at, rest.length - 1)]?.id ?? null) : now));
  }, []);

  const clear = useCallback(() => {
    setDocs([]);
    setActiveId(null);
  }, []);

  const move = useCallback((id, by) => {
    setDocs((list) => {
      const at = list.findIndex((d) => d.id === id);
      const to = at + by;
      if (at < 0 || to < 0 || to >= list.length) return list;
      const next = [...list];
      [next[at], next[to]] = [next[to], next[at]];
      return next;
    });
  }, []);

  const commit = useCallback((id, canvas) => {
    patch(id, (d) => ({ canvas, undo: trimmed([...d.undo, d.canvas]), redo: [], frames: {}, thumb: thumbOf(canvas) }));
  }, [patch]);

  const step = useCallback((id, from, to) => {
    patch(id, (d) => {
      if (!d[from].length) return {};
      const last = d[from][d[from].length - 1];
      const canvas = last === ORIGINAL ? d.original : last;
      if (!canvas) return {};
      return { canvas, [from]: d[from].slice(0, -1), [to]: [...d[to], d.canvas], frames: {}, thumb: thumbOf(canvas) };
    });
  }, [patch]);

  const setFrame = useCallback((id, kind, frame) => patch(id, (d) => ({ frames: { ...d.frames, [kind]: frame } })), [patch]);
  const clearFrames = useCallback(() => setDocs((list) => list.map((d) => (Object.keys(d.frames).length ? { ...d, frames: {} } : d))), []);

  return useMemo(() => ({
    docs, active, activeId, select, addFiles, addCanvas, remove, clear, move, commit, setFrame, clearFrames,
    undo: (id) => step(id, 'undo', 'redo'),
    redo: (id) => step(id, 'redo', 'undo'),
    canvasOf: async (doc) => doc.canvas || fileToCanvas(doc.file)
  }), [docs, active, activeId, select, addFiles, addCanvas, remove, clear, move, commit, setFrame, clearFrames, step]);
}
