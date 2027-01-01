import { useEffect, useState } from 'react';

// Several parts of the page show the same file, so each file is opened once and closed after the last one lets go
const open = new Map();

const take = (file) => {
  let entry = open.get(file);
  if (!entry) {
    entry = { users: 0, timer: 0, doc: null };
    entry.promise = (async () => {
      const { openPdf } = await import('../../utils/pdf/reader');
      entry.doc = await openPdf(await file.arrayBuffer());
      return entry.doc;
    })();
    entry.promise.catch(() => open.delete(file));
    open.set(file, entry);
  }
  clearTimeout(entry.timer);
  entry.users += 1;
  return entry;
};

const letGo = (file, entry) => {
  entry.users -= 1;
  if (entry.users) return;
  clearTimeout(entry.timer);
  entry.timer = setTimeout(() => {
    if (entry.users) return;
    if (open.get(file) === entry) open.delete(file);
    entry.promise.then((doc) => doc.loadingTask.destroy(), () => {});
  }, 3000);
};

/** Opens a PDF for the screen: { doc, error, locked, loading }. */
export default function usePdfDocument(file) {
  const [state, setState] = useState({ file: null });
  useEffect(() => {
    if (!file) return undefined;
    let stopped = false;
    const entry = take(file);
    entry.promise.then(
      (doc) => { if (!stopped) setState({ file, doc }); },
      (err) => { if (!stopped) setState({ file, error: err.message, locked: Boolean(err.locked) }); }
    );
    return () => {
      stopped = true;
      letGo(file, entry);
    };
  }, [file]);
  return file && state.file === file ? state : { doc: null, error: '', loading: Boolean(file) };
}
