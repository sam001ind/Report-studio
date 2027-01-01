import { useCallback, useReducer } from 'react';

let made = 0;
export const newId = () => `${Date.now().toString(36)}${(made += 1)}`;

const EMPTY = { docs: [], active: null, edits: {} };
const START = { past: [], now: EMPTY, future: [], tag: null, at: 0 };

const step = (s, a) => {
  if (a.type === 'undo' && s.past.length) return { past: s.past.slice(0, -1), now: s.past[s.past.length - 1], future: [s.now, ...s.future], tag: null, at: 0 };
  if (a.type === 'redo' && s.future.length) return { past: [...s.past, s.now], now: s.future[0], future: s.future.slice(1), tag: null, at: 0 };
  if (a.type === 'look') return { ...s, now: { ...s.now, active: a.id } };
  if (a.type !== 'change') return s;
  const now = a.make(s.now);
  if (now === s.now) return s;
  // A drag or a typed word is one step for Undo, not fifty
  const same = a.tag && a.tag === s.tag && a.at - s.at < 1200;
  return { past: same ? s.past : [...s.past.slice(-39), s.now], now, future: [], tag: a.tag, at: a.at };
};

/** The open files and what was placed on each, with one Undo for everything. */
export default function usePdfWork() {
  const [state, send] = useReducer(step, START);
  const change = useCallback((make, tag = null) => send({ type: 'change', make, tag, at: Date.now() }), []);
  return {
    ...state.now,
    canUndo: state.past.length > 0,
    canRedo: state.future.length > 0,
    change,
    undo: useCallback(() => send({ type: 'undo' }), []),
    redo: useCallback(() => send({ type: 'redo' }), []),
    look: useCallback((id) => send({ type: 'look', id }), [])
  };
}
