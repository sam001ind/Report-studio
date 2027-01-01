import { useEffect, useState } from 'react';

/** Opens the chosen PDF for on-screen preview and closes it when the file changes. */
export default function usePdfDocument(file) {
  const [state, setState] = useState({ file: null, doc: null, error: '' });
  useEffect(() => {
    if (!file) return undefined;
    let stopped = false;
    let opened = null;
    (async () => {
      const { openPdf, closePdf } = await import('../../utils/pdf/reader');
      try {
        opened = await openPdf(await file.arrayBuffer());
        if (stopped) closePdf(opened);
        else setState({ file, doc: opened, error: '' });
      } catch (err) {
        if (!stopped) setState({ file, doc: null, error: err.message });
      }
    })();
    return () => {
      stopped = true;
      opened?.loadingTask?.destroy();
    };
  }, [file]);
  return state.file === file && file ? state : { doc: null, error: '', loading: Boolean(file) };
}
