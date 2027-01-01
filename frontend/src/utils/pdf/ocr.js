/** Reads scanned pages (pictures of text). Everything runs on this computer; nothing is uploaded. */
import workerUrl from 'tesseract.js/dist/worker.min.js?url';
import coreUrl from 'tesseract.js-core/tesseract-core-simd-lstm.wasm.js?url';
import engUrl from '@tesseract.js-data/eng/4.0.0_best_int/eng.traineddata.gz?url';
import malUrl from '@tesseract.js-data/mal/4.0.0_best_int/mal.traineddata.gz?url';

const LANGUAGE_FILES = { eng: engUrl, mal: malUrl };
const absolute = (url) => new URL(url, document.baseURI).href;

const turned = (canvas, turn) => {
  if (!turn) return canvas;
  const out = document.createElement('canvas');
  [out.width, out.height] = turn % 180 ? [canvas.height, canvas.width] : [canvas.width, canvas.height];
  const ctx = out.getContext('2d');
  ctx.translate(out.width / 2, out.height / 2);
  ctx.rotate((turn * Math.PI) / 180);
  ctx.drawImage(canvas, -canvas.width / 2, -canvas.height / 2);
  return out;
};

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
    /** { pdf, turn }: a page that holds only the words, unseen and in place, to lie over the scan, and how far the scan was turned to read it. Null when nothing was read. */
    readLayer: async (canvas) => {
      const look = async (turn) => {
        const { data } = await worker.recognize(turned(canvas, turn), { pdfTextOnly: true }, { text: true, pdf: true });
        return { turn, sure: data.text.trim() ? data.confidence : 0, pdf: data.pdf };
      };
      let best = await look(0);
      // Hardly any sure words usually means the page was scanned sideways or upside down
      if (best.sure < 60) for (const turn of [90, 270, 180]) {
        const next = await look(turn);
        if (next.sure > best.sure + 10) best = next;
        if (best.sure > 75) break;
      }
      return best.sure ? { pdf: new Uint8Array(best.pdf), turn: best.turn } : null;
    },
    close: () => worker.terminate()
  };
};
