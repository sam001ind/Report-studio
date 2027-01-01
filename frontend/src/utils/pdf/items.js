/**
 * Things people put on a page: text, signatures, highlights, pen marks. A position is a part of the page as seen on
 * screen (0 to 1, from the top left). `pageW` and `pageH` are the size in points of the page it was placed on.
 */
export const LINE_HEIGHT = 1.25;
export const FIRST_LINE = 0.97; // where the first line of writing stands, in text sizes from the top
export const FONT = 'Helvetica, Arial, "Noto Sans Malayalam", "Malayalam Sangam MN", sans-serif';

let ruler;
/** Width and height in points of a text item. */
export const measureText = ({ text, size, bold }) => {
  ruler ||= document.createElement('canvas').getContext('2d');
  ruler.font = `${bold ? 700 : 400} 100px ${FONT}`;
  const lines = (text || ' ').split('\n');
  return { w: Math.max(size * 0.6, ...lines.map((l) => (ruler.measureText(l).width * size) / 100)) + 1, h: lines.length * size * LINE_HEIGHT };
};

/** Gives a text item the box its words need, kept inside the page. */
export const fitText = (item) => {
  const { w, h } = measureText(item);
  const box = { w: Math.min(1, w / item.pageW), h: Math.min(1, h / item.pageH) };
  return { ...item, ...box, x: Math.min(item.x, 1 - box.w), y: Math.min(item.y, 1 - box.h) };
};

/** Where an item goes on a page of `width` by `height` points. It keeps its real size when pages differ. */
export const placeOn = (item, width, height) => {
  const w = item.w * item.pageW;
  const h = item.h * item.pageH;
  const left = Math.max(0, Math.min(item.x * width, width - w));
  const top = Math.max(0, Math.min(item.y * height, height - h));
  return { left, top, w, h };
};

/** "1-3, 5, 8-" to page indexes. An empty text means every page. */
export const parsePages = (text, count) => {
  const clean = String(text ?? '').trim().replace(/\s*([-–])\s*/g, '$1');
  if (!clean) return Array.from({ length: count }, (_, i) => i);
  const pages = new Set();
  for (const part of clean.split(/[,;\s]+/).filter(Boolean)) {
    const m = part.match(/^(\d+)?([-–])?(\d+)?$/);
    if (!m || (!m[1] && !m[3])) throw new Error(`"${part}" is not a page number. Write pages like 1-3, 5.`);
    const from = m[1] ? Number(m[1]) : 1;
    const to = m[2] ? (m[3] ? Number(m[3]) : count) : from;
    for (let p = Math.max(1, Math.min(from, to)); p <= Math.min(count, Math.max(from, to)); p++) pages.add(p - 1);
  }
  if (!pages.size) throw new Error(`This file has ${count} page${count === 1 ? '' : 's'}. None of the pages you typed are in it.`);
  return [...pages].sort((a, b) => a - b);
};

/** The same, for the screen: a list being typed is simply not ready yet. */
export const pagesOrNone = (text, count) => {
  try {
    return parsePages(text, count);
  } catch {
    return [];
  }
};

export const isOnPage = (item, page, count) =>
  item.on === 'all' ? true : item.on === 'last' ? page === count - 1 : item.on === 'some' ? pagesOrNone(item.pages, count).includes(page) : item.page === page;

/** How a PDF will be divided: [{ name, pages }]. Used by the tool and by the coloured page grid. */
export const splitParts = ({ splitMode, splitRange, splitEvery, splitCuts, splitNames }, count) => {
  const all = Array.from({ length: count }, (_, i) => i);
  if (splitMode === 'range') return [{ name: 'split', pages: parsePages(splitRange, count) }];
  if (splitMode === 'each-range') return String(splitRange).split(',').map((r) => r.trim()).filter(Boolean).map((r) => ({ name: `page_${r.replace(/\s/g, '')}`, pages: parsePages(r, count) }));
  const step = splitMode === 'all' ? 1 : Math.max(1, Math.floor(Number(splitEvery)) || 1);
  const starts = splitMode === 'cuts' || splitMode === 'text' ? [0, ...(splitCuts || []).filter((c) => c > 0 && c < count)] : all.filter((i) => i % step === 0);
  const width = String(count).length;
  return [...new Set(starts)].sort((a, b) => a - b).map((from, i, list) => {
    const pages = all.slice(from, list[i + 1] ?? count);
    const range = pages.length > 1 ? `${from + 1}-${from + pages.length}` : String(from + 1).padStart(width, '0');
    return { name: (splitMode === 'text' && splitNames?.[from]) || `page_${range}`, named: Boolean(splitMode === 'text' && splitNames?.[from]), pages };
  });
};
