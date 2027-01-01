/** More PDF tools, built the same way as tools.js: (files, settings, progress) in, { files, message } out. */
import { PDFArray, PDFDict, PDFDocument, PDFName, PDFRawStream, PDFStream, degrees, rgb } from '@cantoo/pdf-lib';
import { baseName, hexToRgb, loadPdf, pdfFile, plural, prepareText, visiblePage, withPages } from './tools';
import { canvasToBytes, readPictures, readWords, renderPage } from './reader';
import { parsePages } from './items';
import { clamp, context, cropCanvas, makeCanvas, pixelsOf, shrinkToFit } from '../image/canvas';
import { paperBrightness } from '../image/signature';

const PAPER = { a4: [595.28, 841.89], a3: [841.89, 1190.55], letter: [612, 792], legal: [612, 1008] };
const name = (text) => PDFName.of(text);

/* ------------------------------------------------------------------ header and footer */

const dateText = () => new Date().toLocaleDateString('en-GB').replaceAll('/', '-');

/** `at` is set for the preview, which holds one page of a longer file. */
export const headerFooter = async ([file], { hf, hfSize, hfColor, hfLine, pageRange, at }) => {
  if (!Object.values(hf).some((t) => t.trim())) throw new Error('Type something for the top or bottom of the page.');
  const pdf = await loadPdf(file);
  const pages = pdf.getPages();
  const targets = parsePages(pageRange, pages.length);
  const size = Number(hfSize) || 9;
  for (const i of targets) {
    const view = visiblePage(pages[i]);
    for (const edge of ['top', 'bottom']) {
      const y = edge === 'top' ? view.height - 22 - size * 0.7 : 22;
      let any = false;
      for (const side of ['left', 'center', 'right']) {
        const text = hf[`${edge}-${side}`].trim()
          .replaceAll('{page}', (at ? at.page : i) + 1)
          .replaceAll('{total}', at ? at.total : pages.length)
          .replaceAll('{file}', baseName(file))
          .replaceAll('{date}', dateText());
        if (!text) continue;
        any = true;
        const stamp = await prepareText(pdf, text, { size, color: hfColor });
        const x = side === 'left' ? 36 : side === 'right' ? view.width - stamp.width - 36 : (view.width - stamp.width) / 2;
        stamp.draw(pages[i], view.point(x, y), view.angle);
      }
      if (any && hfLine) {
        const line = edge === 'top' ? y - size * 0.6 : y + size * 1.25;
        pages[i].drawLine({ start: view.point(36, line), end: view.point(view.width - 36, line), thickness: 0.6, color: hexToRgb(hfColor) });
      }
    }
  }
  return { files: [pdfFile(`${baseName(file)}_header_footer.pdf`, await pdf.save())], message: `Added to ${plural(targets.length, 'page')}.` };
};

/* ------------------------------------------------------------------ paper */

/** Answers in form boxes are drawn into the page first, because only the page itself can be placed on new paper. */
const withFlatForm = async (file) => {
  const pdf = await loadPdf(file);
  try {
    if (pdf.catalog.has(name('AcroForm'))) pdf.getForm().flatten();
  } catch {
    // an unusual form stays as it is
  }
  return pdf;
};

const embedSeen = (out, page) => {
  const b = page.getCropBox();
  // An empty page has nothing that can be embedded
  if (!page.node.Contents()) return null;
  return out.embedPage(page, { left: b.x, bottom: b.y, right: b.x + b.width, top: b.y + b.height });
};

/** Draws an embedded page inside a cell, upright and in proportion. */
const drawInside = (sheet, embedded, view, cell) => {
  const scale = Math.min(cell.w / view.width, cell.h / view.height);
  const [w, h] = [view.width * scale, view.height * scale];
  const [x, y] = [cell.x + (cell.w - w) / 2, cell.y + (cell.h - h) / 2];
  const turned = view.angle % 180 !== 0;
  const at = { 0: [x, y], 90: [x, y + h], 180: [x + w, y + h], 270: [x + w, y] }[view.angle];
  if (embedded) sheet.drawPage(embedded, { x: at[0], y: at[1], width: turned ? h : w, height: turned ? w : h, rotate: degrees(-view.angle) });
  return { x, y, w, h };
};

export const pageSize = async ([file], { psPaper, psTurn, psMargin, pageRange }) => {
  const src = await withFlatForm(file);
  const out = await PDFDocument.create();
  const pages = src.getPages();
  const targets = new Set(parsePages(pageRange, pages.length));
  for (const [i, page] of pages.entries()) {
    if (!targets.has(i)) {
      out.addPage((await out.copyPages(src, [i]))[0]);
      continue;
    }
    const view = visiblePage(page);
    let [w, h] = PAPER[psPaper];
    if (psTurn === 'landscape' || (psTurn === 'auto' && view.width > view.height)) [w, h] = [h, w];
    const m = clamp(Number(psMargin) || 0, 0, 150);
    drawInside(out.addPage([w, h]), await embedSeen(out, page), view, { x: m, y: m, w: w - 2 * m, h: h - 2 * m });
  }
  return { files: [pdfFile(`${baseName(file)}_${psPaper}.pdf`, await out.save())], message: `${plural(targets.size, 'page')} fitted to ${psPaper === 'letter' || psPaper === 'legal' ? `US ${psPaper}` : psPaper.toUpperCase()}. Links and comments are not carried over.` };
};

const GRIDS = { 2: [2, 1], 4: [2, 2], 6: [3, 2], 9: [3, 3] };

export const printLayout = async ([file], { plKind, plPaper, plGap, plLines }) => {
  const src = await withFlatForm(file);
  const pages = src.getPages();
  const booklet = plKind === 'booklet';
  const per = booklet ? 2 : Number(plKind);
  let order = pages.map((_, i) => i);
  if (booklet) {
    const n = Math.ceil(pages.length / 4) * 4;
    order = [];
    for (let i = 0; i < n / 2; i += 2) order.push(n - 1 - i, i, i + 1, n - 2 - i);
  }
  const out = await PDFDocument.create();
  const first = visiblePage(pages[0]);
  const wide = first.width > first.height;
  let [cols, rows] = GRIDS[per];
  let [w, h] = PAPER[plPaper];
  // Two or six upright pages fit best on paper lying on its side; lying pages the other way round
  const lying = cols !== rows ? !wide : wide;
  if (wide && cols !== rows) [cols, rows] = [rows, cols];
  if (booklet) [cols, rows] = [2, 1];
  if (lying || booklet) [w, h] = [h, w];
  const gap = Math.max(0, Number(plGap) || 0);
  const edge = booklet ? gap : Math.max(14, gap);
  const inner = booklet ? 0 : gap;
  const cell = { w: (w - 2 * edge - inner * (cols - 1)) / cols, h: (h - 2 * edge - inner * (rows - 1)) / rows };
  const made = new Map();
  for (let s = 0; s < order.length; s += per) {
    const sheet = out.addPage([w, h]);
    for (const [k, i] of order.slice(s, s + per).entries()) {
      if (i >= pages.length) continue;
      if (!made.has(i)) made.set(i, await embedSeen(out, pages[i]));
      const box = drawInside(sheet, made.get(i), visiblePage(pages[i]), { ...cell, x: edge + (k % cols) * (cell.w + inner), y: h - edge - cell.h - Math.floor(k / cols) * (cell.h + inner) });
      if (plLines) sheet.drawRectangle({ x: box.x, y: box.y, width: box.w, height: box.h, borderColor: rgb(0.6, 0.6, 0.6), borderWidth: 0.5 });
    }
  }
  const sheets = out.getPageCount();
  return {
    files: [pdfFile(`${baseName(file)}_${booklet ? 'booklet' : `${per}_per_sheet`}.pdf`, await out.save())],
    message: booklet ? `Made a booklet of ${plural(sheets / 2, 'sheet')}. Print on both sides, flip on the short edge, then fold.` : `${plural(pages.length, 'page')} on ${plural(sheets, 'sheet side')}.`
  };
};

/* ------------------------------------------------------------------ pictures */

export const extractPictures = async ([file], { imageFormat, pageRange }, progress) => {
  const png = imageFormat === 'png';
  const files = [];
  const seen = new Set();
  await withPages(file, async (page, index, total) => {
    progress?.(`Page ${index + 1} of ${total}`);
    let n = 0;
    for (const { canvas } of await readPictures(page)) {
      if (!png) {
        const ctx = canvas.getContext('2d');
        ctx.globalCompositeOperation = 'destination-over';
        ctx.fillStyle = '#fff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
      }
      const bytes = await canvasToBytes(canvas, png ? 'image/png' : 'image/jpeg', 0.95);
      const print = Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))).join();
      if (seen.has(print)) continue; // the same logo on every page is saved once
      seen.add(print);
      n += 1;
      files.push({ name: `${baseName(file)}_page${index + 1}_${n}.${png ? 'png' : 'jpg'}`, bytes, type: png ? 'image/png' : 'image/jpeg' });
    }
  }, { pages: pageRange });
  if (!files.length) throw new Error('No pictures were found on these pages. To save a whole page as a picture, use PDF to JPG / PNG.');
  return { files, zipName: `${baseName(file)}_pictures.zip`, message: `Saved ${plural(files.length, 'picture')}.` };
};

/** Pages with nothing on them, allowing for a few specks from the scanner. */
export const findBlankPages = async (file, progress) => {
  const blank = [];
  await withPages(file, async (page, index, total) => {
    progress?.(`Page ${index + 1} of ${total}`);
    const canvas = await renderPage(page, Math.min(1, 700 / page.getViewport({ scale: 1 }).height));
    const { data } = pixelsOf(canvas);
    const [w, h] = [canvas.width, canvas.height];
    let ink = 0;
    for (let y = Math.round(h * 0.02); y < h * 0.98; y++) {
      for (let x = Math.round(w * 0.03); x < w * 0.97; x++) {
        const k = (y * w + x) * 4;
        if (Math.min(data[k], data[k + 1], data[k + 2]) < 190) ink += 1;
      }
    }
    if (ink < w * h * 0.00012) blank.push(index);
  });
  return blank;
};

/* ------------------------------------------------------------------ split where words appear */

/** Pages where a new file should start because they have `text`, and the words after it to name each file. */
export const findStarts = async (file, text, progress) => {
  const wanted = text.trim().toLowerCase().split(/\s+/);
  const cuts = [];
  const names = {};
  const used = new Map();
  let last = null;
  await withPages(file, async (page, index, total) => {
    progress?.(`Page ${index + 1} of ${total}`);
    const { words } = await readWords(page);
    const clean = words.map((w) => w.text.normalize('NFC').toLowerCase());
    const at = clean.findIndex((_, i) => wanted.every((w, k) => (k === wanted.length - 1 ? clean[i + k]?.startsWith(w) : clean[i + k] === w)));
    if (at < 0) return;
    const end = at + wanted.length - 1;
    // On a page that lies sideways the words run up or down the page
    const first = words[end].boxes[0];
    const upright = first.w >= first.h || words[end].text.length < 2;
    const turn = (b) => (upright ? b : { x: b.y, y: b.x, w: b.h, h: b.w });
    const row = turn(first);
    const after = [words[end].text.slice(wanted[wanted.length - 1].length)];
    for (let i = end + 1; i < words.length && after.join(' ').length < 40; i++) {
      const box = turn(words[i].boxes[0]);
      const before = turn(words[i - 1].boxes[words[i - 1].boxes.length - 1]);
      const space = Math.max(box.x - before.x - before.w, before.x - box.x - box.w);
      if (Math.abs(box.y - row.y) > row.h * 0.6 || (i > end + 1 && space > row.h * 1.5)) break;
      after.push(words[i].text);
    }
    const value = after.join(' ').replace(/^[\s:.\-–=]+/, '').trim();
    if (value && value === last) return; // the next page of the same student
    last = value;
    cuts.push(index);
    const safe = value.replace(/[\\/:*?"<>|]+/g, '_').slice(0, 60);
    if (!safe) return;
    used.set(safe, (used.get(safe) || 0) + 1);
    names[index] = used.get(safe) > 1 ? `${safe}_${used.get(safe)}` : safe;
  });
  return { cuts, names };
};

/* ------------------------------------------------------------------ hidden details */

const count = (array) => (array instanceof PDFArray ? array.size() : 0);
const notesOn = (page) => {
  const annots = page.node.lookup(name('Annots'));
  return annots instanceof PDFArray ? annots.asArray().map((ref) => page.doc.context.lookup(ref)).filter((a) => a instanceof PDFDict && !['/Link', '/Widget'].includes(String(a.lookup(name('Subtype'))))) : [];
};
const hasScript = (pdf) => {
  const names = pdf.catalog.lookup(name('Names'));
  return (names instanceof PDFDict && names.has(name('JavaScript'))) || pdf.catalog.has(name('AA')) || String((pdf.catalog.lookup(name('OpenAction'))) ?? '').includes('/JavaScript');
};
const attachmentsOf = (pdf) => {
  try {
    return pdf.getAttachments().length;
  } catch {
    return 0;
  }
};

/** What a PDF says about itself and who made it: [[label, value]]. */
export const readHidden = async (file) => {
  const pdf = await loadPdf(file);
  const date = (d) => (d && !Number.isNaN(d.getTime()) ? d.toLocaleString('en-GB', { dateStyle: 'medium', timeStyle: 'short' }) : '');
  const safe = (read) => {
    try {
      return read();
    } catch {
      return '';
    }
  };
  const notes = pdf.getPages().reduce((n, p) => n + notesOn(p).length, 0);
  const attached = attachmentsOf(pdf);
  return {
    notes,
    rows: [
      ['Title', safe(() => pdf.getTitle())], ['Author', safe(() => pdf.getAuthor())], ['Subject', safe(() => pdf.getSubject())], ['Keywords', safe(() => pdf.getKeywords())],
      ['Made with', safe(() => pdf.getCreator())], ['Created', safe(() => date(pdf.getCreationDate()))], ['Changed', safe(() => date(pdf.getModificationDate()))],
      ['Attached files', attached || ''], ['Comments and marks', notes || ''], ['Scripts', hasScript(pdf) ? 'Yes' : '']
    ].filter(([, v]) => v)
  };
};

export const removeHidden = async ([file], { hdNotes }) => {
  const src = await withFlatForm(file);
  for (const page of src.getPages()) {
    for (const key of ['Metadata', 'PieceInfo', 'Thumb', 'AA', 'LastModified']) page.node.delete(name(key));
    const annots = page.node.lookup(name('Annots'));
    if (hdNotes && count(annots)) {
      // Links stay. Everything else, such as comments and their authors, goes.
      page.node.set(name('Annots'), src.context.obj(annots.asArray().filter((ref) => String(src.context.lookup(ref)?.lookup?.(name('Subtype'))) === '/Link')));
    }
  }
  for (const [, object] of src.context.enumerateIndirectObjects()) {
    const dict = object instanceof PDFRawStream || object instanceof PDFStream ? object.dict : object instanceof PDFDict ? object : null;
    dict?.delete(name('Metadata'));
    dict?.delete(name('PieceInfo'));
  }
  // Only the pages go into the new file, so scripts, attachments and older versions are left behind
  const out = await PDFDocument.create({ updateMetadata: false });
  for (const page of await out.copyPages(src, src.getPageIndices())) out.addPage(page);
  return { files: [pdfFile(`${baseName(file)}_clean.pdf`, await out.save())], message: `Saved a copy without author, dates, attachments or scripts${hdNotes ? ', and without comments' : ''}. Words and pictures on the pages are unchanged.` };
};

/* ------------------------------------------------------------------ scans */

/** How far the writing leans, in degrees. Rows of text line up sharply only at the right angle. */
const leanOf = (canvas) => {
  const small = shrinkToFit(canvas, 900);
  const { data, width: w, height: h } = pixelsOf(small);
  const paper = paperBrightness(Float32Array.from({ length: w * h }, (_, p) => data[p * 4 + 1]), w, h);
  const dots = [];
  for (let y = Math.round(h * 0.03); y < h * 0.97; y++) for (let x = Math.round(w * 0.04); x < w * 0.96; x++) if (data[(y * w + x) * 4 + 1] < paper(x, y) * 0.65) dots.push([x - w / 2, y]);
  if (dots.length < 200) return 0;
  const step = Math.ceil(dots.length / 30000);
  const score = (angle) => {
    const t = Math.tan((angle * Math.PI) / 180);
    const rows = new Float64Array(h + w);
    for (let i = 0; i < dots.length; i += step) rows[Math.round(dots[i][1] - dots[i][0] * t + w / 4)] += 1;
    let total = 0;
    for (let i = 1; i < rows.length; i++) total += (rows[i] - rows[i - 1]) ** 2;
    return total;
  };
  const best = (from, to, by) => {
    let [top, angle] = [-1, 0];
    for (let a = from; a <= to + 1e-9; a += by) {
      const s = score(a);
      if (s > top) [top, angle] = [s, a];
    }
    return angle;
  };
  const rough = best(-7, 7, 0.5);
  const fine = best(rough - 0.4, rough + 0.4, 0.1);
  return Math.abs(fine) < 0.15 || score(fine) < score(0) * 1.08 ? 0 : fine;
};

/** The scan itself, without the plain white bands a smaller picture leaves on the page around it. */
const scanArea = ({ data, width: w, height: h }) => {
  const mean = (at, along, step) => {
    let sum = 0;
    for (let i = 0; i < along; i += 2) { const k = (at + i * step) * 4; sum += Math.min(data[k], data[k + 1], data[k + 2]); }
    return sum / Math.ceil(along / 2);
  };
  const edge = (size, read) => {
    let i = 0;
    while (i < size / 2 && read(i) > 252) i += 1;
    // Past a real edge the paper is darker; step over its blurred rim. On white paper this is only the first line of ink.
    return i >= size / 2 ? 0 : i && read(i + 3) < 242 ? i + 3 : i;
  };
  const top = edge(h, (i) => mean(i * w, w, 1));
  const bottom = edge(h, (i) => mean((h - 1 - i) * w, w, 1));
  const left = edge(w, (i) => mean(i, h, w));
  const right = edge(w, (i) => mean(w - 1 - i, h, w));
  return { x: left, y: top, w: w - left - right, h: h - top - bottom };
};

const cleanPage = (whole, { csLook, csStraight }) => {
  const area = scanArea(pixelsOf(whole));
  const canvas = cropCanvas(whole, area.x, area.y, area.w, area.h);
  const image = pixelsOf(canvas);
  const { data, width: w, height: h } = image;
  const whitened = (light, from, span) => {
    // Measured against the paper around it, so shadows and yellow paper turn white
    const paper = paperBrightness(light, w, h);
    for (let y = 0, p = 0; y < h; y++) for (let x = 0; x < w; x++, p++) light[p] = clamp(((light[p] / Math.max(40, paper(x, y)) - from) / span) * 255, 0, 255);
    return light;
  };
  if (csLook === 'color') {
    for (let c = 0; c < 3; c++) {
      const one = whitened(Float32Array.from({ length: w * h }, (_, p) => data[p * 4 + c]), 0.12, 0.8);
      for (let p = 0; p < one.length; p++) data[p * 4 + c] = one[p];
    }
  } else {
    const grey = whitened(Float32Array.from({ length: w * h }, (_, p) => 0.3 * data[p * 4] + 0.59 * data[p * 4 + 1] + 0.11 * data[p * 4 + 2]), csLook === 'bw' ? 0.58 : 0.15, csLook === 'bw' ? 0.14 : 0.75);
    for (let p = 0; p < grey.length; p++) data[p * 4] = data[p * 4 + 1] = data[p * 4 + 2] = grey[p];
  }
  const clean = makeCanvas(whole.width, whole.height);
  const paint = context(clean);
  paint.fillStyle = '#fff';
  paint.fillRect(0, 0, clean.width, clean.height);
  paint.putImageData(image, area.x, area.y);
  const lean = csStraight ? leanOf(clean) : 0;
  if (!lean) return clean;
  const page = makeCanvas(clean.width, clean.height);
  const ctx = context(page);
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, page.width, page.height);
  ctx.translate(page.width / 2, page.height / 2);
  ctx.rotate((-lean * Math.PI) / 180);
  ctx.drawImage(clean, -page.width / 2, -page.height / 2);
  return page;
};

const isScan = async (page) => (await page.getTextContent()).items.reduce((n, i) => n + (i.str?.trim().length || 0), 0) < 8;

export const cleanScan = async ([file], opts, progress) => {
  const src = await loadPdf(file);
  const out = await PDFDocument.create();
  const targets = new Set(parsePages(opts.pageRange, src.getPageCount()));
  let done = 0;
  let kept = 0;
  await withPages(file, async (page, index, total) => {
    progress?.(`Page ${index + 1} of ${total}`);
    const wanted = targets.has(index) && (opts.csText || (await isScan(page)));
    if (!wanted) {
      if (targets.has(index)) kept += 1;
      out.addPage((await out.copyPages(src, [index]))[0]);
      return;
    }
    done += 1;
    const { width, height } = page.getViewport({ scale: 1 });
    const canvas = cleanPage(await renderPage(page, 200 / 72), opts);
    const bytes = await canvasToBytes(canvas, opts.csLook === 'bw' ? 'image/png' : 'image/jpeg', 0.82);
    out.addPage([width, height]).drawImage(opts.csLook === 'bw' ? await out.embedPng(bytes) : await out.embedJpg(bytes), { x: 0, y: 0, width, height });
  });
  if (!done) throw new Error('These pages have real text, not scans, so they are already clean. To change them anyway, turn on "Also pages with real text".');
  return { files: [pdfFile(`${baseName(file)}_clean_scan.pdf`, await out.save())], message: `Cleaned ${plural(done, 'page')}.${kept ? ` ${plural(kept, 'page')} with real text left as they were.` : ''}` };
};

export const makeSearchable = async ([file], { ocr, pageRange }, progress) => {
  const pdf = await loadPdf(file);
  const pages = pdf.getPages();
  let engine = null;
  let done = 0;
  let empty = 0;
  let already = 0;
  try {
    await withPages(file, async (page, index, total) => {
      progress?.(`Page ${index + 1} of ${total}`);
      if (!(await isScan(page))) {
        already += 1;
        return;
      }
      progress?.(`Reading page ${index + 1} of ${total}`);
      engine ||= await (await import('./ocr')).startOcr(ocr);
      const layer = await engine.readLayer(await renderPage(page, 3));
      if (!layer) {
        empty += 1;
        return;
      }
      const [words] = await pdf.embedPdf(layer.pdf);
      const view = visiblePage(pages[index]);
      // The words cover the page exactly, turned the way the writing runs
      const [w, h] = [view.width, view.height];
      const corner = { 0: [0, 0], 90: [w, 0], 180: [w, h], 270: [0, h] }[layer.turn];
      const turned = layer.turn % 180 !== 0;
      pages[index].drawPage(words, { ...view.point(...corner), width: turned ? h : w, height: turned ? w : h, rotate: degrees(view.angle + layer.turn) });
      done += 1;
    }, { pages: pageRange });
  } finally {
    await engine?.close();
  }
  if (!done) throw new Error(already && !empty ? 'These pages already have text that can be searched and copied.' : 'No writing could be read on these pages.');
  return {
    files: [pdfFile(`${baseName(file)}_searchable.pdf`, await pdf.save())],
    message: `${plural(done, 'scanned page')} can now be searched and copied. The pages look the same.${already ? ` ${plural(already, 'page')} already had text.` : ''}${empty ? ` Nothing could be read on ${plural(empty, 'page')}.` : ''} Names and numbers can have mistakes.`
  };
};

/* ------------------------------------------------------------------ several steps in one go */

/** `steps` is [{ name, action, opts }]. Each step works on the file the step before it made. */
export const runSteps = async ([file], { steps }, progress) => {
  if (!steps.length) throw new Error('Add a step first.');
  const all = { ...(await import('./tools')), ...extras() };
  let current = file;
  const skipped = [];
  for (const [i, step] of steps.entries()) {
    const say = (t) => progress?.(`${i + 1}. ${step.name}: ${t}`);
    say('working');
    try {
      const made = await all[step.action]([current], step.opts, say);
      current = new File([made.files[0].bytes], file.name, { type: 'application/pdf' });
    } catch (err) {
      // Nothing to shrink is not a reason to lose the other steps
      if (!err.alreadySmall) throw new Error(`${step.name}: ${err.message}`, { cause: err });
      skipped.push(step.name);
    }
  }
  return { files: [pdfFile(`${baseName(file)}_done.pdf`, new Uint8Array(await current.arrayBuffer()))], message: `${plural(steps.length - skipped.length, 'step')} done.${skipped.length ? ` ${skipped.join(', ')} was not needed, because the file is already small.` : ''}` };
};
const extras = () => ({ headerFooter, pageSize, printLayout, removeHidden, cleanScan, makeSearchable });
