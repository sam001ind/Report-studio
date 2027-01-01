/** Reading PDFs with pdf.js: page pictures, text with positions, and the tables drawn on a page. */
import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
import workerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url';

pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;

// Fonts, character maps and image decoders that some PDFs need. Each is fetched only when a file asks for it.
const assetUrls = Object.fromEntries(
  Object.entries({
    ...import.meta.glob('../../../node_modules/pdfjs-dist/cmaps/*.bcmap', { query: '?url', import: 'default', eager: true }),
    ...import.meta.glob('../../../node_modules/pdfjs-dist/standard_fonts/*.{ttf,pfb}', { query: '?url', import: 'default', eager: true }),
    ...import.meta.glob('../../../node_modules/pdfjs-dist/wasm/*.wasm', { query: '?url', import: 'default', eager: true }),
    ...import.meta.glob('../../../node_modules/pdfjs-dist/iccs/*.icc', { query: '?url', import: 'default', eager: true })
  }).map(([path, url]) => [path.split('/').pop(), url])
);

class BundledAssets {
  async fetch({ filename }) {
    const url = assetUrls[filename];
    if (!url) throw new Error(`Missing PDF asset ${filename}`);
    const res = await fetch(url);
    if (!res.ok) throw new Error(`Could not load ${filename}`);
    return new Uint8Array(await res.arrayBuffer());
  }
}

/** Opens a PDF. The caller must call `doc.loadingTask.destroy()` when finished. */
export const openPdf = async (bytes, password) => {
  const task = pdfjs.getDocument({
    data: new Uint8Array(bytes).slice(), // pdf.js takes ownership of the buffer
    password,
    useWorkerFetch: false,
    BinaryDataFactory: BundledAssets,
    cMapPacked: true,
    isEvalSupported: false
  });
  try {
    return await task.promise;
  } catch (err) {
    task.destroy();
    if (err?.name === 'PasswordException') {
      throw Object.assign(new Error(password ? 'That password is not correct.' : 'This PDF is locked with a password. Open it in PDF Tools and choose Remove a password first.', { cause: err }), { locked: true });
    }
    throw new Error('This file could not be read as a PDF. It may be damaged; try Repair PDF.', { cause: err });
  }
};

export const closePdf = (doc) => doc?.loadingTask?.destroy();

const MAX_CANVAS_PIXELS = 40_000_000;

/** Draws one page. `scale` 1 is 72 dots per inch. */
export const renderPage = async (page, scale, canvas = document.createElement('canvas')) => {
  let viewport = page.getViewport({ scale });
  if (viewport.width * viewport.height > MAX_CANVAS_PIXELS) {
    viewport = page.getViewport({ scale: scale * Math.sqrt(MAX_CANVAS_PIXELS / (viewport.width * viewport.height)) });
  }
  canvas.width = Math.max(1, Math.round(viewport.width));
  canvas.height = Math.max(1, Math.round(viewport.height));
  await page.render({ canvas, viewport, background: '#ffffff' }).promise;
  return canvas;
};

export const canvasToBytes = (canvas, type = 'image/jpeg', quality = 0.92) =>
  new Promise((resolve, reject) => {
    canvas.toBlob(async (blob) => {
      if (!blob) return reject(new Error('This page is too large to turn into an image.'));
      resolve(new Uint8Array(await blob.arrayBuffer()));
    }, type, quality);
  });

/** Which way the writing on the page runs, in degrees clockwise from upright, most common first. */
const writingTurns = (viewport, items) => {
  const counts = new Map();
  for (const item of items) {
    if (!item.str?.trim()) continue;
    const t = pdfjs.Util.transform(viewport.transform, item.transform);
    const turn = (((Math.round(Math.atan2(t[1], t[0]) / (Math.PI / 2)) * 90) % 360) + 360) % 360;
    counts.set(turn, (counts.get(turn) || 0) + item.str.length);
  }
  return [...counts].sort((x, y) => y[1] - x[1]).map(([turn]) => turn);
};

/** Text with positions. `turn` picks writing that runs that way, and gives positions as if the page were turned upright. */
const textPieces = async (page, turn = null) => {
  const content = await page.getTextContent();
  const base = page.getViewport({ scale: 1 });
  const turns = writingTurns(base, content.items);
  const use = turn ?? turns[0] ?? 0;
  const viewport = use ? page.getViewport({ scale: 1, rotation: (page.rotate - use + 360) % 360 }) : base;
  const pieces = [];
  for (const item of content.items) {
    if (!item.str || !item.str.trim()) continue;
    const t = pdfjs.Util.transform(viewport.transform, item.transform);
    if (t[0] <= 0 || Math.abs(t[1]) > Math.abs(t[0])) continue; // runs another way, such as a margin note
    const size = Math.hypot(t[2], t[3]) || item.height || 10;
    const style = content.styles[item.fontName] || {};
    let fontName = '';
    try {
      fontName = page.commonObjs.has(item.fontName) ? page.commonObjs.get(item.fontName)?.name || '' : '';
    } catch {
      // the font name only decides bold text
    }
    pieces.push({
      text: item.str.normalize('NFC'),
      x: t[4],
      y: t[5],
      w: item.width,
      size,
      bold: /bold|black|heavy/i.test(`${fontName} ${style.fontFamily || ''}`)
    });
  }
  return { pieces, width: viewport.width, height: viewport.height, viewport, base, turns };
};

/** The pictures on a page, as canvases. Small ones such as bullets and lines are left out. */
export const readPictures = async (page) => {
  const { OPS, ImageKind } = pdfjs;
  const list = await page.getOperatorList();
  const out = [];
  const seen = new Set();
  for (const [i, fn] of list.fnArray.entries()) {
    if (fn !== OPS.paintImageXObject && fn !== OPS.paintInlineImageXObject) continue;
    const arg = list.argsArray[i][0];
    if (typeof arg === 'string' && seen.has(arg)) continue;
    seen.add(arg);
    const store = typeof arg === 'string' && arg.startsWith('g_') ? page.commonObjs : page.objs;
    const image = typeof arg === 'string' ? await new Promise((resolve) => { store.get(arg, resolve); }) : arg;
    if (!image || image.width < 40 || image.height < 40) continue;
    const canvas = document.createElement('canvas');
    canvas.width = image.width;
    canvas.height = image.height;
    const ctx = canvas.getContext('2d');
    if (image.bitmap) ctx.drawImage(image.bitmap, 0, 0);
    else {
      const pixels = new ImageData(image.width, image.height);
      const { data, kind } = image;
      const row = (image.width + 7) >> 3;
      for (let y = 0, k = 0; y < image.height; y++) {
        for (let x = 0; x < image.width; x++, k++) {
          const bit = kind === ImageKind.GRAYSCALE_1BPP ? ((data[y * row + (x >> 3)] >> (7 - (x & 7))) & 1) * 255 : 0;
          const at = kind === ImageKind.RGBA_32BPP ? k * 4 : k * 3;
          for (let c = 0; c < 3; c++) pixels.data[k * 4 + c] = kind === ImageKind.GRAYSCALE_1BPP ? bit : data[at + c];
          pixels.data[k * 4 + 3] = kind === ImageKind.RGBA_32BPP ? data[at + 3] : 255;
        }
      }
      ctx.putImageData(pixels, 0, 0);
    }
    out.push({ canvas, id: typeof arg === 'string' && arg.startsWith('g_') ? arg : null });
  }
  return out;
};

/** Straight lines drawn on the page (table borders), in page points from the top left. */
const ruledLines = async (page, viewport) => {
  const { OPS, Util } = pdfjs;
  const list = await page.getOperatorList();
  const horizontal = [];
  const vertical = [];
  const add = (a, b) => {
    const dx = Math.abs(a[0] - b[0]);
    const dy = Math.abs(a[1] - b[1]);
    if (dy < 1 && dx > 6) horizontal.push({ at: (a[1] + b[1]) / 2, from: Math.min(a[0], b[0]), to: Math.max(a[0], b[0]) });
    else if (dx < 1 && dy > 4) vertical.push({ at: (a[0] + b[0]) / 2, from: Math.min(a[1], b[1]), to: Math.max(a[1], b[1]) });
  };
  let matrix = viewport.transform;
  const stack = [];
  const at = (x, y) => [matrix[0] * x + matrix[2] * y + matrix[4], matrix[1] * x + matrix[3] * y + matrix[5]];
  const closePathOutline = (points) => {
    const xs = points.map((p) => p[0]);
    const ys = points.map((p) => p[1]);
    const [x0, x1, y0, y1] = [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)];
    // A line is often drawn as a very thin filled box
    if (y1 - y0 < 2.5) return add([x0, (y0 + y1) / 2], [x1, (y0 + y1) / 2]);
    if (x1 - x0 < 2.5) return add([(x0 + x1) / 2, y0], [(x0 + x1) / 2, y1]);
    for (let i = 1; i < points.length; i++) add(points[i - 1], points[i]);
  };
  for (let i = 0; i < list.fnArray.length; i++) {
    const fn = list.fnArray[i];
    const args = list.argsArray[i];
    if (fn === OPS.save) stack.push(matrix);
    else if (fn === OPS.restore) matrix = stack.pop() || matrix;
    else if (fn === OPS.transform) matrix = Util.transform(matrix, args);
    else if (fn === OPS.paintFormXObjectBegin) {
      stack.push(matrix);
      if (args?.[0]) matrix = Util.transform(matrix, args[0]);
    } else if (fn === OPS.paintFormXObjectEnd) matrix = stack.pop() || matrix;
    else if (fn === OPS.constructPath) {
      const data = args?.[1]?.[0];
      if (args[0] === OPS.endPath || !data || typeof data === 'string' || data.length === undefined) continue;
      let points = [];
      const flush = () => {
        if (points.length > 1) closePathOutline(points);
        points = [];
      };
      for (let k = 0; k < data.length; ) {
        const op = data[k++];
        if (op === 0) {
          flush();
          points = [at(data[k], data[k + 1])];
          k += 2;
        } else if (op === 1) {
          points.push(at(data[k], data[k + 1]));
          k += 2;
        } else if (op === 2 || op === 3) {
          k += op === 2 ? 6 : 4;
          points = []; // curves are not table borders
        } else if (op === 4) {
          if (points.length > 2) points.push(points[0]);
        } else break;
      }
      flush();
    }
  }
  return { horizontal, vertical };
};

const distinct = (values, tolerance) => {
  const out = [];
  for (const v of [...values].sort((a, b) => a - b)) {
    if (!out.length || v - out[out.length - 1] > tolerance) out.push(v);
  }
  return out;
};

/** Groups border lines that touch each other into tables with column and row edges. */
const findGrids = ({ horizontal, vertical }) => {
  if (horizontal.length < 2 || vertical.length < 2 || horizontal.length + vertical.length > 20000) return [];
  const T = 3;
  const lines = [...horizontal.map((l) => ({ ...l, h: true })), ...vertical.map((l) => ({ ...l, h: false }))];
  const parent = lines.map((_, i) => i);
  const find = (i) => {
    while (parent[i] !== i) {
      parent[i] = parent[parent[i]];
      i = parent[i];
    }
    return i;
  };
  const hs = lines.map((l, i) => [l, i]).filter(([l]) => l.h);
  const vs = lines.map((l, i) => [l, i]).filter(([l]) => !l.h).sort((a, b) => a[0].at - b[0].at);
  for (const [h, hi] of hs) {
    let lo = 0;
    let hiIdx = vs.length;
    while (lo < hiIdx) {
      const mid = (lo + hiIdx) >> 1;
      if (vs[mid][0].at < h.from - T) lo = mid + 1;
      else hiIdx = mid;
    }
    for (let j = lo; j < vs.length && vs[j][0].at <= h.to + T; j++) {
      const v = vs[j][0];
      if (v.from - T <= h.at && v.to + T >= h.at) parent[find(hi)] = find(vs[j][1]);
    }
  }
  const groups = new Map();
  lines.forEach((l, i) => {
    const root = find(i);
    if (!groups.has(root)) groups.set(root, { xs: [], ys: [] });
    groups.get(root)[l.h ? 'ys' : 'xs'].push(l.at);
  });
  return [...groups.values()]
    .map((g) => ({ xs: distinct(g.xs, T), ys: distinct(g.ys, T) }))
    .filter((g) => g.xs.length >= 3 && g.ys.length >= 2)
    .sort((a, b) => a.ys[0] - b.ys[0]);
};

const joinPieces = (pieces) => {
  const sorted = [...pieces].sort((a, b) => a.x - b.x);
  let text = '';
  let end = null;
  for (const p of sorted) {
    if (end !== null && p.x - end > p.size * 0.12 && !text.endsWith(' ') && !p.text.startsWith(' ')) text += ' ';
    text += p.text;
    end = p.x + p.w;
  }
  return text.replace(/\s+/g, ' ').trim();
};

/** Lines of text from top to bottom. Each line is split into segments where there is a wide gap. */
const toLines = (pieces) => {
  const rows = [];
  for (const p of [...pieces].sort((a, b) => a.y - b.y || a.x - b.x)) {
    const row = rows[rows.length - 1];
    if (row && Math.abs(p.y - row.y) <= Math.max(1.5, Math.min(p.size, row.size) * 0.45)) {
      row.pieces.push(p);
      row.size = Math.max(row.size, p.size);
    } else rows.push({ y: p.y, size: p.size, pieces: [p] });
  }
  return rows.map((row) => {
    row.pieces.sort((a, b) => a.x - b.x);
    const segments = [];
    for (const p of row.pieces) {
      const last = segments[segments.length - 1];
      if (last && p.x - last.to < Math.max(6, p.size * 1.1)) {
        last.pieces.push(p);
        last.to = Math.max(last.to, p.x + p.w);
      } else segments.push({ from: p.x, to: p.x + p.w, pieces: [p] });
    }
    return {
      y: row.y,
      size: row.size,
      bold: row.pieces.every((p) => p.bold),
      segments: segments.map((s) => ({ from: s.from, to: s.to, text: joinPieces(s.pieces) })),
      text: segments.map((s) => joinPieces(s.pieces)).join('   ')
    };
  });
};

/** Lines up rows of segments into columns. Used for tables that have no border lines. */
const alignColumns = (lines) => {
  const counts = new Map();
  for (const l of lines) if (l.segments.length > 1) counts.set(l.segments.length, (counts.get(l.segments.length) || 0) + 1);
  if (!counts.size) return lines.map((l) => l.segments.map((s) => s.text));
  const common = [...counts].sort((a, b) => b[1] - a[1] || b[0] - a[0])[0][0];
  const columns = [];
  const ordered = [...lines].sort((a, b) => Number(b.segments.length === common) - Number(a.segments.length === common));
  for (const line of ordered) {
    if (line.segments.length < 2) continue;
    for (const s of line.segments) {
      const hit = columns.find((c) => Math.min(c.to, s.to) - Math.max(c.from, s.from) > 0);
      if (!hit) columns.push({ from: s.from, to: s.to });
      else if (line.segments.length === common) {
        hit.from = Math.min(hit.from, s.from);
        hit.to = Math.max(hit.to, s.to);
      }
    }
  }
  columns.sort((a, b) => a.from - b.from);
  return lines.map((line) => {
    if (line.segments.length === 1) return [line.segments[0].text];
    const cells = new Array(columns.length).fill('');
    for (const s of line.segments) {
      let best = 0;
      let bestScore = -Infinity;
      columns.forEach((c, i) => {
        const overlap = Math.min(c.to, s.to) - Math.max(c.from, s.from);
        if (overlap > bestScore) {
          bestScore = overlap;
          best = i;
        }
      });
      cells[best] = cells[best] ? `${cells[best]} ${s.text}` : s.text;
    }
    return cells;
  });
};

/**
 * The page as blocks in reading order: { type: 'table', rows } or { type: 'line', text, size, bold }.
 * `pieces` can be passed in when the text comes from OCR.
 */
export const readBlocks = async (page, ocrPieces = null) => {
  const text = await textPieces(page);
  const pieces = ocrPieces || text.pieces;
  const grids = ocrPieces ? [] : findGrids(await ruledLines(page, text.viewport));
  const blocks = [];
  const used = new Set();
  for (const grid of grids) {
    const { xs, ys } = grid;
    const cells = ys.slice(1).map(() => xs.slice(1).map(() => []));
    let count = 0;
    pieces.forEach((p, i) => {
      if (used.has(i)) return;
      const cx = p.x + Math.min(p.w / 2, 20);
      const cy = p.y - p.size * 0.3;
      if (cx < xs[0] || cx > xs[xs.length - 1] || cy < ys[0] || cy > ys[ys.length - 1]) return;
      const col = xs.findIndex((x, k) => k > 0 && cx <= x) - 1;
      const row = ys.findIndex((y, k) => k > 0 && cy <= y) - 1;
      if (col < 0 || row < 0) return;
      cells[row][col].push(p);
      used.add(i);
      count += 1;
    });
    if (!count) continue;
    const rows = cells
      .map((row) => row.map((cell) => toLines(cell).map((l) => l.segments.map((s) => s.text).join(' ')).join(' ')))
      .filter((row) => row.some(Boolean));
    const keep = xs.slice(1).map((_, c) => rows.some((r) => r[c]));
    blocks.push({ type: 'table', y: ys[0], rows: rows.map((r) => r.filter((_, c) => keep[c])) });
  }
  const lines = toLines(pieces.filter((_, i) => !used.has(i)));
  let run = [];
  const flush = () => {
    if (run.filter((l) => l.segments.length > 1).length >= 2) {
      blocks.push({ type: 'table', y: run[0].y, rows: alignColumns(run) });
    } else for (const l of run) blocks.push({ type: 'line', y: l.y, text: l.text, size: l.size, bold: l.bold });
    run = [];
  };
  for (const line of lines) {
    const table = blocks.find((b) => b.type === 'table' && run.length && b.y > run[run.length - 1].y && b.y < line.y);
    if (table || (run.length && line.y - run[run.length - 1].y > Math.max(line.size, 9) * 3.2)) flush();
    if (line.segments.length > 1 || (run.length && run.some((l) => l.segments.length > 1))) run.push(line);
    else {
      flush();
      blocks.push({ type: 'line', y: line.y, text: line.text, size: line.size, bold: line.bold });
    }
  }
  flush();
  return {
    blocks: blocks.sort((a, b) => a.y - b.y),
    width: text.width,
    height: text.height,
    characters: text.pieces.reduce((n, p) => n + p.text.trim().length, 0)
  };
};

const wordsFrom = (pieces) => {
  const measure = document.createElement('canvas').getContext('2d');
  measure.font = '20px sans-serif';
  const words = [];
  const rows = [];
  for (const p of [...pieces].sort((a, b) => a.y - b.y || a.x - b.x)) {
    const row = rows[rows.length - 1];
    if (row && Math.abs(p.y - row.y) <= Math.max(1.5, p.size * 0.45)) row.pieces.push(p);
    else rows.push({ y: p.y, pieces: [p] });
  }
  rows.forEach((row, line) => {
    row.pieces.sort((a, b) => a.x - b.x);
    let previousEnd = null;
    for (const p of row.pieces) {
      const total = measure.measureText(p.text).width || 1;
      const joins = previousEnd !== null && p.x - previousEnd <= p.size * 0.12 && !/^\s/.test(p.text);
      let first = true;
      for (const m of p.text.matchAll(/\S+/g)) {
        const from = p.x + (measure.measureText(p.text.slice(0, m.index)).width / total) * p.w;
        const to = p.x + (measure.measureText(p.text.slice(0, m.index + m[0].length)).width / total) * p.w;
        const box = { x: from, y: p.y - p.size * 0.95, w: to - from, h: p.size * 1.25 };
        const last = words[words.length - 1];
        if (first && joins && m.index === 0 && last && last.line === line) {
          last.text += m[0];
          last.boxes.push(box);
        } else words.push({ text: m[0], line, boxes: [box] });
        first = false;
      }
      previousEnd = /\s$/.test(p.text) ? null : p.x + p.w;
    }
  });
  return words;
};

/** Every word with its box, used to compare two files and to find text to black out. Includes sideways writing. */
export const readWords = async (page) => {
  const { turns, base } = await textPieces(page);
  const words = [];
  for (const turn of turns) {
    const { pieces, viewport } = await textPieces(page, turn);
    for (const word of wordsFrom(pieces)) {
      if (turn) {
        word.boxes = word.boxes.map((b) => {
          const p = base.convertToViewportPoint(...viewport.convertToPdfPoint(b.x, b.y));
          const q = base.convertToViewportPoint(...viewport.convertToPdfPoint(b.x + b.w, b.y + b.h));
          return { x: Math.min(p[0], q[0]), y: Math.min(p[1], q[1]), w: Math.abs(p[0] - q[0]), h: Math.abs(p[1] - q[1]) };
        });
      }
      words.push(word);
    }
  }
  return { words, width: base.width, height: base.height };
};
