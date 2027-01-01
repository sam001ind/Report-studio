/**
 * Turns HTML into PDF pages using the browser's own text layout, so Malayalam and every other script comes out
 * right. Each page is a sharp picture with an invisible text layer, so English text can still be searched and copied.
 */
import { PDFDocument, StandardFonts, TextRenderingMode } from '@cantoo/pdf-lib';
import { canvasToBytes } from './reader';

// The built-in PDF fonts only have these letters; the library writes "?" for any other
export const isPdfFontText = (text) => /^[\u0020-\u007E\u00A0-\u00FF\u20AC\u2018\u2019\u201A\u201C\u201D\u201E\u2013\u2014\u2022\u2026\u2122]*$/.test(text);

const PX_PER_PT = 96 / 72;
const RENDER_SCALE = 2;

const BASE_CSS = `
  html, body { margin: 0; padding: 0; background: #fff; color: #000; }
  body { display: flow-root; font-family: "Calibri", "Carlito", "Arial", "Noto Sans Malayalam", "Malayalam Sangam MN", sans-serif; overflow-wrap: break-word; }
  img { max-width: 100%; }
`;

const loadedImage = (src) =>
  new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('The browser could not draw this content.'));
    img.src = src;
  });

const inlineImages = async (doc) => {
  let missing = 0;
  for (const img of doc.querySelectorAll('img')) {
    img.removeAttribute('srcset');
    img.removeAttribute('loading');
    const src = img.getAttribute('src') || '';
    if (src.startsWith('data:')) continue;
    try {
      const res = await fetch(src);
      const blob = await res.blob();
      if (!res.ok || !blob.type.startsWith('image/')) throw new Error('not an image');
      img.src = await new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(reader.result);
        reader.onerror = reject;
        reader.readAsDataURL(blob);
      });
    } catch {
      img.removeAttribute('src');
      missing += 1;
    }
  }
  await Promise.all([...doc.querySelectorAll('img[src]')].map((img) => img.decode().catch(() => null)));
  return missing;
};

/** Where each page starts, moved up so that a line of text, a picture or a table row is not cut in two. */
const pageStarts = (boxes, forced, total, pageHeight) => {
  const starts = [0];
  boxes.sort((a, b) => a.top - b.top);
  let y = 0;
  while (total - y > 1) {
    const brk = forced.find((f) => f > y + 1 && f <= y + pageHeight);
    let end = brk ?? y + pageHeight;
    if (!brk && end < total) {
      let moved = true;
      while (moved) {
        moved = false;
        for (const b of boxes) {
          if (b.top >= end) break;
          if (b.bottom > end + 0.5 && b.top > y + 1 && b.bottom - b.top <= pageHeight) {
            end = b.top;
            moved = true;
            break;
          }
        }
      }
    }
    if (end >= total - 1) break;
    starts.push(end);
    y = end;
  }
  return starts;
};

/**
 * @param html     body HTML (scripts never run)
 * @param options  page size and margin in points, extra css, onProgress(page, pages)
 */
export const htmlToPdf = async (html, { width = 595.28, height = 841.89, margin = 40, css = '', title = '', onProgress } = {}) => {
  const contentWidth = Math.round((width - margin * 2) * PX_PER_PT);
  const pageHeight = (height - margin * 2) * PX_PER_PT;
  const frame = document.createElement('iframe');
  frame.setAttribute('sandbox', 'allow-same-origin'); // no allow-scripts
  frame.setAttribute('aria-hidden', 'true');
  frame.style.cssText = `position:fixed;left:-20000px;top:0;width:${contentWidth}px;height:1000px;border:0;visibility:hidden`;
  document.body.appendChild(frame);
  try {
    const doc = frame.contentDocument;
    const parsed = new DOMParser().parseFromString(html, 'text/html');
    parsed.querySelectorAll('script, iframe, object, embed, link, meta, base').forEach((el) => el.remove());
    const styles = [...parsed.querySelectorAll('style')].map((s) => s.textContent).join('\n');
    parsed.querySelectorAll('style').forEach((el) => el.remove());
    const bodyStyle = parsed.body.getAttribute('style');
    doc.open();
    doc.write('<!DOCTYPE html><html><head></head><body></body></html>');
    doc.close();
    const styleEl = doc.createElement('style');
    styleEl.textContent = `${BASE_CSS}\n${css}\n${styles}`;
    doc.head.appendChild(styleEl);
    if (bodyStyle) doc.body.setAttribute('style', bodyStyle);
    for (const node of [...parsed.body.childNodes]) doc.body.appendChild(doc.importNode(node, true));
    const missingImages = await inlineImages(doc);
    if (doc.fonts?.ready) await doc.fonts.ready;

    const total = Math.ceil(Math.max(doc.body.scrollHeight, doc.documentElement.scrollHeight === 1000 ? 0 : doc.documentElement.scrollHeight));
    const words = [];
    const boxes = [];
    const walker = doc.createTreeWalker(doc.body, 4 /* text */);
    const range = doc.createRange();
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      for (const m of node.data.matchAll(/\S+/g)) {
        range.setStart(node, m.index);
        range.setEnd(node, m.index + m[0].length);
        const r = range.getBoundingClientRect();
        if (r.width <= 0 || r.height <= 0) continue;
        words.push({ text: m[0], left: r.left, top: r.top, width: r.width, height: r.height });
        boxes.push({ top: r.top, bottom: r.bottom });
      }
    }
    for (const el of doc.querySelectorAll('img, tr, .keep-together')) {
      const r = el.getBoundingClientRect();
      if (r.height > 0) boxes.push({ top: r.top, bottom: r.bottom });
    }
    const forced = [...doc.querySelectorAll('.page-break')].map((el) => el.getBoundingClientRect().top).sort((a, b) => a - b);
    const starts = pageStarts(boxes, forced, total, pageHeight);

    const markup = [...doc.body.childNodes].map((n) => new XMLSerializer().serializeToString(n)).join('');
    const svgStyle = styleEl.textContent
      .replace(/\b(?:html\s*,\s*)?body\b(?=[^{}]*\{)/g, '.pdf-body')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;');
    const bodyAttr = (bodyStyle || '').replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');

    const pdf = await PDFDocument.create();
    if (title) pdf.setTitle(title);
    const font = await pdf.embedFont(StandardFonts.Helvetica);
    for (let i = 0; i < starts.length; i++) {
      onProgress?.(i + 1, starts.length);
      const start = starts[i];
      const sliceHeight = Math.min((starts[i + 1] ?? total) - start, pageHeight);
      const svg =
        `<svg xmlns="http://www.w3.org/2000/svg" width="${contentWidth * RENDER_SCALE}" height="${Math.ceil(sliceHeight) * RENDER_SCALE}" viewBox="0 0 ${contentWidth} ${Math.ceil(sliceHeight)}">` +
        `<foreignObject x="0" y="${-start}" width="${contentWidth}" height="${total + 10}">` +
        `<div xmlns="http://www.w3.org/1999/xhtml"><style>${svgStyle}</style><div class="pdf-body" style="${bodyAttr}">${markup}</div></div>` +
        '</foreignObject></svg>';
      // XML does not allow control characters, which some Word files contain
      // eslint-disable-next-line no-control-regex
      const clean = svg.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
      const img = await loadedImage(`data:image/svg+xml;charset=utf-8,${encodeURIComponent(clean)}`);
      const canvas = document.createElement('canvas');
      canvas.width = contentWidth * RENDER_SCALE;
      canvas.height = Math.ceil(sliceHeight) * RENDER_SCALE;
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);

      const page = pdf.addPage([width, height]);
      const drawHeight = Math.ceil(sliceHeight) / PX_PER_PT;
      const picture = await pdf.embedJpg(await canvasToBytes(canvas, 'image/jpeg', 0.93));
      page.drawImage(picture, { x: margin, y: height - margin - drawHeight, width: width - margin * 2, height: drawHeight });
      for (const w of words) {
        if (w.top < start - 0.5 || w.top >= start + sliceHeight) continue;
        if (!isPdfFontText(w.text)) continue; // this word stays a picture only
        const natural = font.widthOfTextAtSize(w.text, 10);
        const size = Math.min((w.width / PX_PER_PT / natural) * 10, w.height / PX_PER_PT);
        page.drawText(w.text, {
          x: margin + w.left / PX_PER_PT,
          y: height - margin - (w.top - start + w.height * 0.78) / PX_PER_PT,
          size,
          font,
          renderMode: TextRenderingMode.Invisible
        });
      }
    }
    return { bytes: await pdf.save(), pages: starts.length, missingImages };
  } finally {
    frame.remove();
  }
};

/** HTML as strict XML, which is what the browser needs to draw it inside a picture. */
export const htmlToXhtml = (html) => {
  const parsed = new DOMParser().parseFromString(html, 'text/html');
  parsed.querySelectorAll('script, iframe, object, embed, link, meta, base').forEach((el) => el.remove());
  const nodes = [...parsed.head.querySelectorAll('style'), ...parsed.body.childNodes];
  return nodes.map((n) => new XMLSerializer().serializeToString(n)).join('');
};

export const escapeHtml = (text) =>
  String(text ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
