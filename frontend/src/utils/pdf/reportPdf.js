/**
 * jsPDF's own fonts only have English letters, so a Malayalam name came out as stray symbols in the report PDFs.
 * createReportPdf() gives a normal jsPDF document that also writes every other script correctly: English stays real
 * text, and each Malayalam stretch is drawn by the browser (which joins the letters properly) and placed in line.
 * autoTable works with it unchanged. Rotated, justified and letter-spaced text keep jsPDF's own behaviour.
 */
import { jsPDF } from 'jspdf';
import { isPdfFontText } from './pdfFontText.js';

const MEASURE_PX = 100;
const PX_PER_PT = 4; // about 300 dots per inch, sharp in print
const FAMILY =
  '"Noto Sans Malayalam", "Malayalam Sangam MN", "Nirmala UI", "Kartika", Helvetica, Arial, sans-serif';

const isPlain = (text) => isPdfFontText(text.replace(/[\t\r\n]/g, ' '));

/** Splits a line into stretches the PDF fonts can write and stretches they cannot. */
export const splitScripts = (text) => {
  const parts = [];
  // a space or sign between two Malayalam words stays with them, so the words keep their natural spacing
  for (const piece of String(text).match(/\s+|[^\s]+/g) || []) {
    for (const bit of isPlain(piece) ? [piece] : splitWord(piece)) {
      const plain = isPlain(bit);
      const last = parts[parts.length - 1];
      if (last && last.plain === plain) last.text += bit;
      else parts.push({ text: bit, plain });
    }
  }
  for (let i = 1; i < parts.length - 1; i++) {
    if (parts[i].plain && /^\s+$/.test(parts[i].text)) {
      parts[i - 1].text += parts[i].text + parts[i + 1].text;
      parts.splice(i, 2);
      i--;
    }
  }
  return parts;
};

const splitWord = (word) => {
  const out = [];
  for (const letter of Array.from(word)) {
    const plain = isPlain(letter);
    if (out.length && isPlain(out[out.length - 1]) === plain) out[out.length - 1] += letter;
    else out.push(letter);
  }
  return out;
};

// Malayalam vowel signs must never be cut from their letter when a very long word is broken over two lines
const letters = (text) =>
  typeof Intl !== 'undefined' && Intl.Segmenter
    ? Array.from(new Intl.Segmenter('ml', { granularity: 'grapheme' }).segment(text), (s) => s.segment)
    : text.match(/\P{M}\p{M}*/gu) || [text];

/** Breaks text into lines no wider than maxWidth; widthOf gives the width of a string in the same unit. */
export const wrapText = (text, maxWidth, widthOf) => {
  const fits = (s) => widthOf(s) <= maxWidth + 1e-6;
  return String(text)
    .split(/\r?\n/)
    .flatMap((paragraph) => {
      const lines = [];
      let line = '';
      for (const word of paragraph.split(/[ \t]+/)) {
        const joined = line ? `${line} ${word}` : word;
        if (fits(joined)) {
          line = joined;
          continue;
        }
        if (line) lines.push(line);
        line = '';
        if (fits(word)) {
          line = word;
          continue;
        }
        for (const letter of letters(word)) {
          if (line && !fits(line + letter)) {
            lines.push(line);
            line = '';
          }
          line += letter;
        }
      }
      lines.push(line);
      return lines;
    });
};

const needsHelp = (text) =>
  Array.isArray(text) ? text.some((t) => typeof t === 'string' && !isPlain(t)) : typeof text === 'string' && !isPlain(text);

let measuring;
const cssFont = (style, px) =>
  `${/italic|oblique/.test(style) ? 'italic ' : ''}${/bold/.test(style) ? 'bold ' : ''}${px}px ${FAMILY}`;

export const createReportPdf = (...args) => {
  const doc = new jsPDF(...args);
  const own = {
    text: doc.text,
    split: doc.splitTextToSize,
    unitWidth: doc.getStringUnitWidth
  };
  const widths = new Map();
  const pictures = new Map();

  // Widths are in "em" (1 = the font size), like jsPDF's own getStringUnitWidth
  const pictureWidth = (text, style) => {
    const key = `${style}|${text}`;
    if (!widths.has(key)) {
      measuring ||= document.createElement('canvas').getContext('2d');
      measuring.font = cssFont(style, MEASURE_PX);
      widths.set(key, measuring.measureText(text).width / MEASURE_PX);
    }
    return widths.get(key);
  };

  const unitWidth = (text, options) =>
    splitScripts(text).reduce(
      (sum, part) =>
        sum +
        (part.plain
          ? own.unitWidth.call(doc, part.text, options)
          : pictureWidth(part.text, (options?.font || doc.getFont()).fontStyle)),
      0
    );

  const drawPicture = (text, x, baseline, size) => {
    const style = doc.getFont().fontStyle;
    const color = doc.getTextColor();
    const key = `${style}|${size}|${color}|${text}`;
    if (!pictures.has(key)) {
      const px = size * PX_PER_PT;
      const canvas = document.createElement('canvas');
      const ctx = canvas.getContext('2d', { willReadFrequently: true });
      ctx.font = cssFont(style, px);
      const ink = ctx.measureText(text);
      const left = Math.ceil(Math.max(0, ink.actualBoundingBoxLeft)) + 2;
      const up = Math.ceil(ink.actualBoundingBoxAscent) + 2;
      const width = left + Math.ceil(ink.actualBoundingBoxRight) + 2;
      const height = up + Math.ceil(ink.actualBoundingBoxDescent) + 2;
      if (width <= 4 || height <= 4) {
        pictures.set(key, null); // only invisible characters
      } else {
        canvas.width = width;
        canvas.height = height;
        ctx.font = cssFont(style, px);
        ctx.fillStyle = color;
        ctx.fillText(text, left, up);
        pictures.set(key, { data: canvas.toDataURL('image/png'), alias: `script-${pictures.size}`, left, up, width, height });
      }
    }
    const pic = pictures.get(key);
    if (!pic) return;
    const unit = PX_PER_PT * doc.internal.scaleFactor;
    doc.addImage(pic.data, 'PNG', x - pic.left / unit, baseline - pic.up / unit, pic.width / unit, pic.height / unit, pic.alias, 'FAST');
  };

  doc.getStringUnitWidth = (text, options) =>
    needsHelp(text) ? unitWidth(text, options) : own.unitWidth.call(doc, text, options);

  doc.getTextWidth = (text) => (doc.getStringUnitWidth(text) * doc.getFontSize()) / doc.internal.scaleFactor;

  doc.splitTextToSize = (text, maxWidth, options) => {
    if (!needsHelp(text)) return own.split.call(doc, text, maxWidth, options);
    const size = options?.fontSize || doc.getFontSize();
    const widthOf = (s) => (doc.getStringUnitWidth(s) * size) / doc.internal.scaleFactor;
    return [text].flat().flatMap((t) => wrapText(t, maxWidth, widthOf));
  };

  doc.text = (text, x, y, options, ...rest) => {
    if (!needsHelp(text)) return own.text.call(doc, text, x, y, options, ...rest);
    const { align = 'left', maxWidth } = typeof options === 'object' && options ? options : {};
    const size = doc.getFontSize();
    const unit = doc.internal.scaleFactor;
    const lines = maxWidth ? doc.splitTextToSize(text, maxWidth) : [text].flat().flatMap((t) => String(t).split(/\r?\n/));
    lines.forEach((line, i) => {
      const width = (unitWidth(line) * size) / unit;
      let left = x - (align === 'center' ? width / 2 : align === 'right' ? width : 0);
      const baseline = y + (i * size * doc.getLineHeightFactor()) / unit;
      for (const part of splitScripts(line)) {
        if (part.plain) own.text.call(doc, part.text, left, baseline);
        else drawPicture(part.text, left, baseline, size);
        left += (unitWidth(part.text) * size) / unit;
      }
    });
    return doc;
  };

  return doc;
};

/** A file name that keeps Malayalam letters; only signs that a file name cannot hold are replaced. */
export const safeFileName = (name) => String(name ?? '').replace(/[^\p{L}\p{M}\p{N}\p{Cf}_-]/gu, '_');

/** Adds a file to a ZIP without replacing another one that ended up with the same name. */
export const addToZip = (zip, path, content) => {
  const [, stem, ext] = path.match(/^(.*?)(\.[^./]+)?$/s);
  let name = path;
  for (let n = 2; zip.file(name); n++) name = `${stem} (${n})${ext || ''}`;
  zip.file(name, content);
};
