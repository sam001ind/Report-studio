/** Reads scanned pages (pictures of text). Everything runs on this computer; nothing is uploaded. */
import workerUrl from 'tesseract.js/dist/worker.min.js?url';
import coreUrl from 'tesseract.js-core/tesseract-core-simd-lstm.wasm.js?url';
import engUrl from '@tesseract.js-data/eng/4.0.0_best_int/eng.traineddata.gz?url';
import malUrl from '@tesseract.js-data/mal/4.0.0_best_int/mal.traineddata.gz?url';

const LANGUAGE_FILES = { eng: engUrl, mal: malUrl };
const absolute = (url) => new URL(url, document.baseURI).href;

/** `languages` is 'eng' or 'eng+mal'. Call `close()` when finished. */
export const startOcr = async (languages = 'eng') => {
  const { createWorker } = await import('tesseract.js');
  // The reader asks for "<language>.traineddata.gz"; point it at the copies that ship with this app
  const files = Object.fromEntries(Object.entries(LANGUAGE_FILES).map(([code, url]) => [code, absolute(url)]));
  const script = `
    const files = ${JSON.stringify(files)};
    const original = self.fetch.bind(self);
    self.fetch = (url, options) => {
      const match = /([a-z]+)\\.traineddata/.exec(String(url));
      return original(match && files[match[1]] ? files[match[1]] : url, options);
    };
    importScripts(${JSON.stringify(absolute(workerUrl))});`;
  const workerPath = URL.createObjectURL(new Blob([script], { type: 'text/javascript' }));
  let worker;
  try {
    worker = await createWorker(languages, 1, { workerPath, workerBlobURL: false, corePath: absolute(coreUrl), langPath: absolute('./'), cacheMethod: 'none' });
  } catch (err) {
    throw new Error('The scan reader could not start. Reload the page and try again.', { cause: err });
  } finally {
    URL.revokeObjectURL(workerPath);
  }
  return {
    /** Text pieces in page points, in the same form as the text layer of a normal PDF. */
    read: async (canvas, scale) => {
      const { data } = await worker.recognize(canvas, {}, { blocks: true });
      const pieces = [];
      for (const block of data.blocks || []) {
        for (const paragraph of block.paragraphs) {
          for (const line of paragraph.lines) {
            const size = ((line.bbox.y1 - line.bbox.y0) / scale) * 0.75;
            for (const word of line.words) {
              if (!word.text.trim() || word.confidence < 20) continue;
              pieces.push({
                text: word.text,
                x: word.bbox.x0 / scale,
                y: line.baseline ? (line.baseline.y0 + line.baseline.y1) / 2 / scale : line.bbox.y1 / scale,
                w: (word.bbox.x1 - word.bbox.x0) / scale,
                size,
                bold: false
              });
            }
          }
        }
      }
      return pieces;
    },
    close: () => worker.terminate()
  };
};
