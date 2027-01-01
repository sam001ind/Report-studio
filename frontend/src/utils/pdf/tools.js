/**
 * The work behind each PDF tool. Every function takes the chosen file (or files) and the settings, and returns
 * { files: [{ name, bytes, type }], message }. Nothing leaves this computer.
 */
import { PDFArray, PDFBool, PDFDict, PDFDocument, PDFName, PDFRawStream, StandardFonts, decodePDFRawStream, degrees, rgb } from '@cantoo/pdf-lib';
import { canvasToBytes, closePdf, openPdf, readBlocks, readWords, renderPage } from './reader';
import { escapeHtml, htmlToPdf, isPdfFontText } from './htmlToPdf';
import { FIRST_LINE, LINE_HEIGHT, isOnPage, parsePages, placeOn, splitParts } from './items';

const PDF = 'application/pdf';
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const DOCX_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const A4 = [595.28, 841.89];

export const baseName = (file) => file.name.replace(/\.[^/.]+$/, '');
export const pdfFile = (name, bytes) => ({ name, bytes, type: PDF });
export const plural = (n, word) => `${n} ${word}${n === 1 ? '' : 's'}`;

/** Loads a PDF for editing. Files that open without a password but carry an owner lock also load. */
export const loadPdf = async (file, password) => {
  const bytes = new Uint8Array(await file.arrayBuffer());
  try {
    return await PDFDocument.load(bytes, { updateMetadata: false, ...(password ? { password } : {}) });
  } catch (err) {
    if (/encrypt|password/i.test(`${err?.name} ${err?.message}`)) {
      if (!password) {
        try {
          return await PDFDocument.load(bytes, { updateMetadata: false, password: '' });
        } catch {
          // a real password is needed
        }
      }
      throw new Error(password ? 'That password is not correct.' : `${file.name} is locked with a password. Open it in PDF Tools and choose Remove a password first.`, { cause: err });
    }
    throw new Error(`${file.name} could not be read as a PDF. It may be damaged; try Repair PDF.`, { cause: err });
  }
};

export const hexToRgb = (hex) => {
  const n = parseInt(String(hex || '#000000').replace('#', ''), 16);
  return rgb(((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255);
};

/** The page as people see it: size after rotation and crop, and a way to place things on it. */
export const visiblePage = (page) => {
  const box = page.getCropBox();
  const angle = ((page.getRotation().angle % 360) + 360) % 360;
  const turned = angle === 90 || angle === 270;
  return {
    width: turned ? box.height : box.width,
    height: turned ? box.width : box.height,
    angle,
    // (x, y) from the bottom left of the page on screen
    point: (x, y) => {
      if (angle === 90) return { x: box.x + box.width - y, y: box.y + x };
      if (angle === 180) return { x: box.x + box.width - x, y: box.y + box.height - y };
      if (angle === 270) return { x: box.x + y, y: box.y + box.height - x };
      return { x: box.x + x, y: box.y + y };
    }
  };
};

const canvasFromText = (text, size, color, bold) => {
  const scale = 4;
  const canvas = document.createElement('canvas');
  const ctx = canvas.getContext('2d');
  const font = `${bold ? '700' : '400'} ${size * scale}px Arial, "Noto Sans Malayalam", "Malayalam Sangam MN", sans-serif`;
  ctx.font = font;
  const m = ctx.measureText(text);
  const ascent = Math.ceil(Math.max(m.actualBoundingBoxAscent, size * scale * 0.72));
  const descent = Math.ceil(Math.max(m.actualBoundingBoxDescent, size * scale * 0.1));
  canvas.width = Math.ceil(m.width) + 4;
  canvas.height = ascent + descent;
  ctx.font = font;
  ctx.fillStyle = color;
  ctx.fillText(text, 2, ascent);
  return { canvas, width: canvas.width / scale, height: canvas.height / scale, descent: descent / scale };
};

/** One stamp of text. Scripts that the built-in PDF font lacks, such as Malayalam, are stamped as a sharp picture. */
export const prepareText = async (pdf, text, { size, color, bold = false, opacity = 1 }) => {
  const font = await pdf.embedFont(bold ? StandardFonts.HelveticaBold : StandardFonts.Helvetica);
  if (!isPdfFontText(text)) {
    const pic = canvasFromText(text, size, color, bold);
    const image = await pdf.embedPng(await canvasToBytes(pic.canvas, 'image/png'));
    return {
      width: pic.width,
      draw: (page, at, turn) => {
        const a = (turn * Math.PI) / 180;
        page.drawImage(image, {
          x: at.x + Math.sin(a) * pic.descent,
          y: at.y - Math.cos(a) * pic.descent,
          width: pic.width,
          height: pic.height,
          rotate: degrees(turn),
          opacity
        });
      }
    };
  }
  return {
    width: font.widthOfTextAtSize(text, size),
    draw: (page, at, turn) => page.drawText(text, { x: at.x, y: at.y, size, font, color: hexToRgb(color), rotate: degrees(turn), opacity })
  };
};

/** JPG and PNG as they are; anything else the browser can open is converted first. Photos keep their rotation. */
export const embedPicture = async (pdf, file) => {
  const bytes = new Uint8Array(await file.arrayBuffer());
  if (bytes[0] === 0x89 && bytes[1] === 0x50) {
    try {
      return await pdf.embedPng(bytes);
    } catch {
      // convert below
    }
  }
  let bitmap;
  try {
    bitmap = await createImageBitmap(file, { imageOrientation: 'from-image' });
  } catch (err) {
    throw new Error(`${file.name} is not an image this browser can open. Use JPG, PNG or WebP.`, { cause: err });
  }
  if (bytes[0] === 0xff && bytes[1] === 0xd8) {
    const raw = await pdf.embedJpg(bytes);
    // Phone photos are often stored sideways with a rotation note that PDF ignores
    if (raw.width === bitmap.width && raw.height === bitmap.height && !hasExifRotation(bytes)) return raw;
  }
  const canvas = document.createElement('canvas');
  canvas.width = bitmap.width;
  canvas.height = bitmap.height;
  const ctx = canvas.getContext('2d');
  const photo = bytes[0] === 0xff;
  if (photo) {
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
  }
  ctx.drawImage(bitmap, 0, 0);
  const out = await canvasToBytes(canvas, photo ? 'image/jpeg' : 'image/png', 0.95);
  return photo ? pdf.embedJpg(out) : pdf.embedPng(out);
};

const hasExifRotation = (bytes) => {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let at = 2;
  while (at + 10 < view.byteLength && view.getUint8(at) === 0xff) {
    const size = view.getUint16(at + 2);
    if (view.getUint8(at + 1) === 0xe1 && view.getUint32(at + 4) === 0x45786966) {
      const tiff = at + 10;
      const little = view.getUint16(tiff) === 0x4949;
      const dir = tiff + view.getUint32(tiff + 4, little);
      if (dir + 2 > view.byteLength) return false;
      for (let i = 0, n = view.getUint16(dir, little); i < n && dir + 14 + i * 12 <= view.byteLength; i++) {
        if (view.getUint16(dir + 2 + i * 12, little) === 0x0112) return view.getUint16(dir + 10 + i * 12, little) > 1;
      }
      return false;
    }
    at += 2 + size;
  }
  return false;
};

/** Runs `work(page, index, total)` for each page with pdf.js, then closes the file. */
export const withPages = async (file, work, { pages, password } = {}) => {
  const doc = await openPdf(await file.arrayBuffer(), password);
  try {
    const wanted = pages === undefined ? null : parsePages(pages, doc.numPages);
    const list = wanted || Array.from({ length: doc.numPages }, (_, i) => i);
    const out = [];
    for (const index of list) {
      const page = await doc.getPage(index + 1);
      out.push(await work(page, index, doc.numPages));
      page.cleanup();
    }
    return out;
  } finally {
    closePdf(doc);
  }
};

export const addPicturePage = async (pdf, canvas, width, height, { quality = 0.9 } = {}) => {
  const page = pdf.addPage([width, height]);
  page.drawImage(await pdf.embedJpg(await canvasToBytes(canvas, 'image/jpeg', quality)), { x: 0, y: 0, width, height });
  return page;
};

/* ------------------------------------------------------------------ organise */

export const merge = async (files) => {
  const out = await PDFDocument.create();
  for (const file of files) {
    const src = await loadPdf(file);
    for (const page of await out.copyPages(src, src.getPageIndices())) out.addPage(page);
  }
  return { files: [pdfFile('merged_document.pdf', await out.save())], message: `Merged ${files.length} files into ${plural(out.getPageCount(), 'page')}.` };
};

export const split = async ([file], opts, progress) => {
  const src = await loadPdf(file);
  const parts = splitParts(opts, src.getPageCount());
  if (!parts.length) throw new Error('Type the page ranges first, such as 1-3, 4-6.');
  const files = [];
  for (const { name, named, pages } of parts) {
    if (parts.length > 1) progress?.(`Part ${files.length + 1} of ${parts.length}`);
    const out = await PDFDocument.create();
    for (const page of await out.copyPages(src, pages)) out.addPage(page);
    files.push(pdfFile(named ? `${name}.pdf` : `${baseName(file)}_${name}.pdf`, await out.save()));
  }
  if (opts.splitMode === 'range') return { files, message: `Took ${plural(parts[0].pages.length, 'page')} into a new PDF.` };
  return { files, zipName: `${baseName(file)}_pages.zip`, message: `Split into ${plural(files.length, 'file')}.` };
};

/** `order` is a list of { index, turn, file?, blank? } in the new order. `file` is another PDF the page comes from. */
export const organize = async ([file], { order }) => {
  if (!order?.length) throw new Error('Keep at least one page.');
  const out = await PDFDocument.create();
  const pages = new Array(order.length);
  const sources = new Map();
  order.forEach((p, at) => {
    if (p.blank) return;
    const from = p.file || file;
    if (!sources.has(from)) sources.set(from, []);
    sources.get(from).push({ at, index: p.index });
  });
  for (const [from, wanted] of sources) {
    const src = await loadPdf(from);
    // Pages copied together share their fonts and pictures. A second copy of a page needs its own round.
    let left = wanted;
    while (left.length) {
      const round = left.filter((w, i) => left.findIndex((x) => x.index === w.index) === i);
      const copies = await out.copyPages(src, round.map((w) => w.index));
      round.forEach((w, i) => { pages[w.at] = copies[i]; });
      left = left.filter((w) => !round.includes(w));
    }
  }
  let size = A4;
  order.forEach((p, i) => {
    if (p.blank) {
      const near = pages.slice(i).find(Boolean);
      const view = visiblePage(pages[i - 1] || near || out.addPage(A4));
      size = [view.width, view.height];
      if (!pages[i - 1] && !near) out.removePage(0);
      pages[i] = out.addPage(size);
      return;
    }
    if (p.turn) pages[i].setRotation(degrees((pages[i].getRotation().angle + p.turn) % 360));
    out.addPage(pages[i]);
  });
  return { files: [pdfFile(`${baseName(file)}_organized.pdf`, await out.save())], message: `Saved ${plural(pages.length, 'page')} in the new order.` };
};

export const deletePages = async ([file], { removePages }) => {
  if (!String(removePages || '').trim()) throw new Error('Choose the pages to remove first.');
  const pdf = await loadPdf(file);
  const gone = parsePages(removePages, pdf.getPageCount());
  if (gone.length === pdf.getPageCount()) throw new Error('That would remove every page.');
  const keep = pdf.getPageIndices().filter((i) => !gone.includes(i));
  const out = await PDFDocument.create();
  for (const page of await out.copyPages(pdf, keep)) out.addPage(page);
  return { files: [pdfFile(`${baseName(file)}_pages_removed.pdf`, await out.save())], message: `Removed ${plural(gone.length, 'page')}; ${keep.length} left.` };
};

/* ------------------------------------------------------------------ to PDF */

export const imagesToPdf = async (files, { imgPageSize, imgOrientation, imgMargin }, progress) => {
  const pdf = await PDFDocument.create();
  const sizes = { a4: A4, letter: [612, 792] };
  for (const [i, file] of files.entries()) {
    progress?.(`Image ${i + 1} of ${files.length}`);
    const image = await embedPicture(pdf, file);
    const margin = Math.max(0, Number(imgMargin) || 0);
    let [w, h] = sizes[imgPageSize] || [image.width * 0.75 + margin * 2, image.height * 0.75 + margin * 2];
    const landscape = imgOrientation === 'landscape' || (imgOrientation === 'auto' && image.width > image.height);
    if (sizes[imgPageSize] && landscape) [w, h] = [h, w];
    const scale = Math.min((w - margin * 2) / image.width, (h - margin * 2) / image.height);
    const fit = imgPageSize === 'fit' ? 0.75 : scale;
    const [dw, dh] = [image.width * fit, image.height * fit];
    pdf.addPage([w, h]).drawImage(image, { x: (w - dw) / 2, y: (h - dh) / 2, width: dw, height: dh });
  }
  const name = files.length === 1 ? `${baseName(files[0])}.pdf` : 'converted_images.pdf';
  return { files: [pdfFile(name, await pdf.save())], message: `Put ${plural(files.length, 'image')} into a PDF.` };
};

// jsPDF's built-in fonts only have Western European letters
const plainForJsPdf = (text) =>
  String(text ?? '')
    .replace(/[\u2018\u2019\u201A]/g, "'")
    .replace(/[\u201C\u201D\u201E]/g, '"')
    .replace(/[\u2013\u2014\u2212]/g, '-')
    .replace(/\u2026/g, '...')
    .replace(/\u2022/g, '-')
    .replace(/[\u00A0\u2000-\u200B\u202F\uFEFF]/g, ' ');
// eslint-disable-next-line no-control-regex
const isWestern = (text) => /^[\u0000-\u00FF]*$/.test(text);

export const excelToPdf = async ([file], { sheetOrientation }, progress) => {
  const [XLSX, { readWorkbook }, { jsPDF }, { default: autoTable }] = await Promise.all([
    import('xlsx'), import('../readWorkbook.js'), import('jspdf'), import('jspdf-autotable')
  ]);
  const workbook = readWorkbook(await file.arrayBuffer(), { cellDates: true });
  const sheets = [];
  workbook.SheetNames.forEach((name, i) => {
    if (workbook.Workbook?.Sheets?.[i]?.Hidden) return;
    let rows = XLSX.utils
      .sheet_to_json(workbook.Sheets[name], { header: 1, raw: false, defval: '', blankrows: false })
      .map((r) => r.map((c) => plainForJsPdf(c).trim()));
    rows = rows.filter((r) => r.some(Boolean));
    if (!rows.length) return;
    const width = Math.max(...rows.map((r) => r.length));
    const keep = Array.from({ length: width }, (_, c) => rows.some((r) => r[c]));
    sheets.push({ name, rows: rows.map((r) => keep.flatMap((k, c) => (k ? [r[c] || ''] : []))) });
  });
  if (!sheets.length) throw new Error('There is no data in this spreadsheet.');
  const columns = Math.max(...sheets.map((s) => s.rows[0].length));
  const landscape = sheetOrientation === 'landscape' || (sheetOrientation !== 'portrait' && columns > 6);
  const big = columns > 14;
  const fontSize = columns > 24 ? 5 : columns > 14 ? 6.5 : columns > 9 ? 7 : 8;
  const title = baseName(file);

  if (sheets.some((s) => !isWestern(s.name) || s.rows.some((r) => !isWestern(r.join(''))))) {
    const [w, h] = big ? [A4[1], 1190.55] : A4;
    const html = sheets
      .map(
        (s, i) =>
          `<h2 class="${i ? 'page-break' : ''}">${escapeHtml(sheets.length > 1 ? `${title}: ${s.name}` : title)}</h2><table><thead><tr>${s.rows[0]
            .map((c) => `<th>${escapeHtml(c)}</th>`)
            .join('')}</tr></thead><tbody>${s.rows.slice(1).map((r) => `<tr>${r.map((c) => `<td>${escapeHtml(c)}</td>`).join('')}</tr>`).join('')}</tbody></table>`
      )
      .join('');
    const made = await htmlToPdf(html, {
      width: landscape ? h : w,
      height: landscape ? w : h,
      margin: 30,
      title,
      css: `h2{font-size:17px;margin:0 0 10px} table{border-collapse:collapse;width:100%;font-size:${fontSize * 1.33}px} th,td{border:1px solid #999;padding:3px 5px;text-align:left;vertical-align:top} th{background:#176b87;color:#fff}`,
      onProgress: (p, n) => progress?.(`Page ${p} of ${n}`)
    });
    return { files: [pdfFile(`${title}.pdf`, made.bytes)], message: `Converted ${plural(sheets.length, 'sheet')} to ${plural(made.pages, 'page')}.` };
  }

  const doc = new jsPDF({ orientation: landscape ? 'landscape' : 'portrait', unit: 'pt', format: big ? 'a3' : 'a4' });
  sheets.forEach((s, i) => {
    if (i) doc.addPage();
    doc.setFontSize(13);
    doc.text(plainForJsPdf(sheets.length > 1 ? `${title}: ${s.name}` : title), 30, 34);
    autoTable(doc, {
      head: [s.rows[0]],
      body: s.rows.slice(1),
      startY: 46,
      margin: { left: 30, right: 30, bottom: 34 },
      theme: 'grid',
      styles: { fontSize, cellPadding: columns > 14 ? 2 : 4, overflow: 'linebreak' },
      headStyles: { fillColor: [23, 107, 135], textColor: 255 }
    });
  });
  const pages = doc.getNumberOfPages();
  for (let p = 1; p <= pages; p++) {
    doc.setPage(p);
    doc.setFontSize(8);
    doc.text(`Page ${p} of ${pages}`, doc.internal.pageSize.getWidth() / 2, doc.internal.pageSize.getHeight() - 16, { align: 'center' });
  }
  return { files: [pdfFile(`${title}.pdf`, new Uint8Array(doc.output('arraybuffer')))], message: `Converted ${plural(sheets.length, 'sheet')} to ${plural(pages, 'page')}.` };
};

const DOCUMENT_CSS = `
  body { font-size: 15px; line-height: 1.4; }
  p { margin: 0 0 9px; } h1 { font-size: 26px; } h2 { font-size: 21px; } h3 { font-size: 18px; }
  h1, h2, h3, h4 { margin: 14px 0 8px; line-height: 1.25; }
  table { border-collapse: collapse; margin: 8px 0; width: 100%; } td, th { border: 1px solid #555; padding: 4px 7px; vertical-align: top; text-align: left; }
  hr.page-break { border: 0; margin: 0; height: 0; } td p, th p { margin: 0; } .align-center { text-align: center; } .align-right { text-align: right; } .align-justify { text-align: justify; }
`;

export const wordToPdf = async ([file], _opts, progress) => {
  const { default: mammoth } = await import('mammoth');
  const aligned = (el) => {
    if (el.children) el = { ...el, children: el.children.map(aligned) };
    if (el.type === 'paragraph' && !el.styleId && ['center', 'right', 'both'].includes(el.alignment)) {
      return { ...el, styleId: `og-${el.alignment}`, styleName: `og-${el.alignment}` };
    }
    return el;
  };
  let result;
  try {
    result = await mammoth.convertToHtml(
      { arrayBuffer: await file.arrayBuffer() },
      {
        transformDocument: aligned,
        styleMap: [
          "p[style-name='og-center'] => p.align-center:fresh",
          "p[style-name='og-right'] => p.align-right:fresh",
          "p[style-name='og-both'] => p.align-justify:fresh",
          "p[style-name='Title'] => h1.align-center:fresh",
          "br[type='page'] => hr.page-break:fresh",
          'u => u'
        ]
      }
    );
  } catch (err) {
    throw new Error('This is not a .docx file. For an old .doc file, open it in Word and save it as .docx first.', { cause: err });
  }
  if (!result.value.trim()) throw new Error('There is no text in this document.');
  const made = await htmlToPdf(result.value, { margin: 56, css: DOCUMENT_CSS, title: baseName(file), onProgress: (p, n) => progress?.(`Page ${p} of ${n}`) });
  return { files: [pdfFile(`${baseName(file)}.pdf`, made.bytes)], message: `Converted to ${plural(made.pages, 'page')}. Headers, footers and exact page breaks can differ from Word.` };
};

export const pptToPdf = async ([file], _opts, progress) => {
  const { readPptx } = await import('./pptx');
  const deck = await readPptx(await file.arrayBuffer());
  const made = await htmlToPdf(deck.html, { width: deck.width, height: deck.height, margin: 0, title: baseName(file), onProgress: (p, n) => progress?.(`Slide ${p} of ${n}`) });
  const skipped = deck.unsupported ? ` ${plural(deck.unsupported, 'chart, diagram or picture')} could not be converted and is marked on the slide.` : '';
  return { files: [pdfFile(`${baseName(file)}.pdf`, made.bytes)], message: `Converted ${plural(deck.count, 'slide')}.${skipped}` };
};

export const htmlCodeToPdf = async (_files, { htmlCode }, progress) => {
  if (!htmlCode.trim()) throw new Error('Paste the HTML first.');
  const made = await htmlToPdf(htmlCode, { margin: 36, css: 'body{font-size:16px}', title: 'HTML export', onProgress: (p, n) => progress?.(`Page ${p} of ${n}`) });
  const missing = made.missingImages ? ` ${plural(made.missingImages, 'picture')} could not be loaded from the web and was left out.` : '';
  return { files: [pdfFile('html_export.pdf', made.bytes)], message: `Made ${plural(made.pages, 'page')}.${missing}` };
};

/* ------------------------------------------------------------------ from PDF */

export const pdfToImages = async ([file], { imageFormat, imageDpi, pageRange }, progress) => {
  const png = imageFormat === 'png';
  const files = await withPages(
    file,
    async (page, index, total) => {
      progress?.(`Page ${index + 1} of ${total}`);
      const canvas = await renderPage(page, Number(imageDpi) / 72);
      const bytes = await canvasToBytes(canvas, png ? 'image/png' : 'image/jpeg', 0.92);
      canvas.width = 0;
      return { name: `${baseName(file)}_page_${String(index + 1).padStart(String(total).length, '0')}.${png ? 'png' : 'jpg'}`, bytes, type: png ? 'image/png' : 'image/jpeg' };
    },
    { pages: pageRange }
  );
  return { files, zipName: `${baseName(file)}_images.zip`, message: `Saved ${plural(files.length, 'page')} as ${png ? 'PNG' : 'JPG'}.` };
};

const OCR_SCALE = 3; // 216 dots per inch
const SCANNED_LIMIT = 8; // characters; a page with fewer is a picture of text

/** Reads every page as blocks, using OCR for scanned pages when it is turned on. */
const readDocument = async (file, { ocr, pageRange }, progress) => {
  let engine = null;
  let scanned = 0;
  try {
    const pages = await withPages(
      file,
      async (page, index, total) => {
        progress?.(`Page ${index + 1} of ${total}`);
        let read = await readBlocks(page);
        if (read.characters < SCANNED_LIMIT) {
          scanned += 1;
          if (ocr && ocr !== 'off') {
            progress?.(`Reading scanned page ${index + 1} of ${total}`);
            if (!engine) engine = await (await import('./ocr')).startOcr(ocr);
            const canvas = await renderPage(page, OCR_SCALE);
            read = await readBlocks(page, await engine.read(canvas, OCR_SCALE));
            if (!read.blocks.length) scanned -= 1; // an empty page, not a scan
          }
        }
        return { ...read, number: index + 1 };
      },
      { pages: pageRange }
    );
    if (!pages.some((p) => p.blocks.length)) {
      throw new Error(scanned && (!ocr || ocr === 'off') ? 'This PDF is a scan, so it has no text to copy. Turn on "Read scanned pages".' : 'No text was found in this PDF.');
    }
    return { pages, scanned, usedOcr: Boolean(engine) };
  } finally {
    await engine?.close();
  }
};

const ocrNote = ({ scanned, usedOcr }) =>
  usedOcr && scanned ? ` ${plural(scanned, 'page')} ${scanned === 1 ? 'was' : 'were'} read from a scan, so check names and numbers.` : scanned ? ` ${plural(scanned, 'scanned page')} had no text and ${scanned === 1 ? 'was' : 'were'} skipped.` : '';

/** Numbers become numbers, but PRNs, seat numbers and codes with leading zeros stay as text. */
const cellValue = (text) => {
  const clean = text.replace(/(\d),(?=\d{2,3}(\D|$))/g, '$1');
  return /^-?(0|[1-9]\d{0,10})(\.\d+)?$/.test(clean) ? Number(clean) : text;
};

export const pdfToExcel = async ([file], { excelLayout, ocr, pageRange }, progress) => {
  const XLSX = await import('xlsx');
  const doc = await readDocument(file, { ocr, pageRange }, progress);
  const book = XLSX.utils.book_new();
  const addSheet = (rows, name) => {
    const sheet = XLSX.utils.aoa_to_sheet(rows.map((r) => r.map(cellValue)));
    const widths = [];
    for (const r of rows) if (r.length > 1) r.forEach((c, i) => { widths[i] = Math.min(60, Math.max(widths[i] || 8, String(c).length + 2)); });
    sheet['!cols'] = Array.from(widths, (wch) => ({ wch: wch || 8 }));
    XLSX.utils.book_append_sheet(book, sheet, name);
  };
  let tables = 0;
  let tableRows = 0;
  const all = [];
  let lastHeader = '';
  for (const page of doc.pages) {
    const rows = [];
    for (const block of page.blocks) {
      if (block.type === 'line') {
        if (excelLayout !== 'tables') rows.push([block.text]);
        continue;
      }
      tables += 1;
      const header = JSON.stringify(block.rows[0]);
      // The heading row repeated at the top of every page is kept once
      const body = excelLayout !== 'pages' && header === lastHeader ? block.rows.slice(1) : block.rows;
      lastHeader = header;
      tableRows += body.length;
      rows.push(...body);
    }
    if (excelLayout === 'pages') {
      if (rows.length) addSheet(rows, `Page ${page.number}`);
    } else all.push(...rows);
  }
  if (excelLayout !== 'pages') {
    if (!all.length) throw new Error('No table was found. Choose "Everything in one sheet" to get the text as well.');
    addSheet(all, excelLayout === 'tables' ? 'Tables' : 'PDF data');
  }
  const bytes = new Uint8Array(XLSX.write(book, { bookType: 'xlsx', type: 'array', compression: true }));
  const found = tables ? `${plural(tableRows, 'table row')} found` : 'No table was found, so the text is in the first column';
  return { files: [{ name: `${baseName(file)}.xlsx`, bytes, type: XLSX_TYPE }], message: `${plural(doc.pages.length, 'page')} read. ${found}.${ocrNote(doc)}` };
};

export const pdfToWord = async ([file], { ocr, pageRange }, progress) => {
  const doc = await readDocument(file, { ocr, pageRange }, progress);
  const { writeDocx } = await import('./docx');
  return {
    files: [{ name: `${baseName(file)}.docx`, bytes: await writeDocx(doc.pages), type: DOCX_TYPE }],
    message: `Converted ${plural(doc.pages.length, 'page')}. Text and tables are editable; pictures are not copied.${ocrNote(doc)}`
  };
};

export const pdfToText = async ([file], { ocr, pageRange, textFormat }, progress) => {
  const doc = await readDocument(file, { ocr, pageRange }, progress);
  const csv = textFormat === 'csv';
  const quote = (c) => (/[",\n]/.test(c) ? `"${c.replace(/"/g, '""')}"` : c);
  const text = csv
    ? doc.pages.flatMap((p) => p.blocks.flatMap((b) => (b.type === 'line' ? [quote(b.text)] : b.rows.map((r) => r.map(quote).join(','))))).join('\r\n')
    : doc.pages.map((p) => `--- Page ${p.number} ---\n${p.blocks.map((b) => (b.type === 'line' ? b.text : b.rows.map((r) => r.join('\t')).join('\n'))).join('\n')}`).join('\n\n');
  return {
    files: [{ name: `${baseName(file)}.${csv ? 'csv' : 'txt'}`, bytes: new TextEncoder().encode(`\uFEFF${text}`), type: csv ? 'text/csv' : 'text/plain' }],
    text,
    message: `Copied the text of ${plural(doc.pages.length, 'page')}.${ocrNote(doc)}`
  };
};

/** Fonts must be inside the file, and nothing may run or play. Otherwise the pages are saved as pictures. */
const canStayAsText = (pdf) => {
  for (const [, obj] of pdf.context.enumerateIndirectObjects()) {
    const dict = obj instanceof PDFDict ? obj : obj instanceof PDFRawStream ? obj.dict : null;
    if (!dict) continue;
    const type = dict.lookup(PDFName.of('Type'))?.toString();
    const subtype = dict.lookup(PDFName.of('Subtype'))?.toString();
    if (type === '/Font' && subtype !== '/Type0' && subtype !== '/Type3') {
      const info = dict.lookup(PDFName.of('FontDescriptor'));
      if (!(info instanceof PDFDict) || !['FontFile', 'FontFile2', 'FontFile3'].some((k) => info.has(PDFName.of(k)))) return false;
    }
    if (['/JavaScript', '/Launch', '/Sound', '/Movie', '/RichMedia'].includes(dict.lookup(PDFName.of('S'))?.toString())) return false;
    if (type === '/Annot' || dict.has(PDFName.of('AA')) || dict.has(PDFName.of('AcroForm')) || type === '/Filespec') return false;
    if (dict.lookup(PDFName.of('ColorSpace'))?.toString() === '/DeviceCMYK' || dict.has(PDFName.of('TR'))) return false;
  }
  return true;
};

export const toPdfA = async ([file], _opts, progress) => {
  const src = await loadPdf(file);
  const out = await PDFDocument.create();
  const asText = canStayAsText(src);
  if (asText) {
    for (const page of await out.copyPages(src, src.getPageIndices())) out.addPage(page);
  } else {
    await withPages(file, async (page, index, total) => {
      progress?.(`Page ${index + 1} of ${total}`);
      const { width, height } = page.getViewport({ scale: 1 });
      await addPicturePage(out, await renderPage(page, 200 / 72), width, height);
    });
  }
  out.setTitle(src.getTitle() || baseName(file));
  out.convertToPDFA({ conformance: '2B' });
  return {
    files: [pdfFile(`${baseName(file)}_PDFA.pdf`, await out.save({ useObjectStreams: false }))],
    message: asText
      ? 'Saved as PDF/A-2b. The text stays searchable.'
      : 'Saved as PDF/A-2b. This file had fonts or features PDF/A does not allow, so its pages were saved as 200 dpi pictures.'
  };
};

/* ------------------------------------------------------------------ edit */

const TICK = [[0.05, 0.55], [0.38, 0.9], [0.95, 0.1]];
const CROSS = [[[0.1, 0.1], [0.9, 0.9]], [[0.9, 0.1], [0.1, 0.9]]];

/** Draws everything placed on the pages in Edit and Sign. See items.js for what an item holds. */
const placeItems = async (file, items, ending) => {
  const ready = (items || []).filter((it) => it.type !== 'text' || it.text.trim());
  if (!ready.length) throw new Error('Put something on a page first.');
  const pdf = await loadPdf(file);
  const pages = pdf.getPages();
  const used = new Set();
  for (const item of ready) {
    const on = pages.filter((_, i) => isOnPage(item, i, pages.length));
    if (!on.length) throw new Error(`One of the things you placed has no page to go on. Check its page numbers; this file has ${plural(pages.length, 'page')}.`);
    const opacity = (item.opacity ?? 100) / 100;
    const lines = [];
    if (item.type === 'text') for (const line of item.text.split('\n')) lines.push(line.trim() ? await prepareText(pdf, line, { ...item, opacity }) : null);
    const image = item.type === 'image' ? await pdf.embedPng(await canvasToBytes(item.canvas, 'image/png')) : null;
    for (const page of on) {
      used.add(page);
      const view = visiblePage(page);
      const { left, top, w, h } = placeOn(item, view.width, view.height);
      const at = (x, y) => view.point(left + x * w, view.height - top - y * h);
      const color = item.color ? hexToRgb(item.color) : undefined;
      const stroke = (points) => points.slice(1).forEach((p, i) => page.drawLine({ start: at(...points[i]), end: at(...p), thickness: item.thick || 2, color, lineCap: 1, opacity }));
      if (item.type === 'text') lines.forEach((line, n) => line?.draw(page, view.point(left, view.height - top - (FIRST_LINE + n * LINE_HEIGHT) * item.size), view.angle));
      else if (image) page.drawImage(image, { ...at(0, 1), width: w, height: h, rotate: degrees(view.angle), opacity });
      else if (item.type === 'pen') stroke(item.points.length > 1 ? item.points : [item.points[0], item.points[0]]);
      else if (item.type === 'tick') stroke(TICK);
      else if (item.type === 'cross') CROSS.forEach(stroke);
      else {
        const [p, q] = [at(0, 0), at(1, 1)];
        const box = { x: Math.min(p.x, q.x), y: Math.min(p.y, q.y), width: Math.abs(p.x - q.x), height: Math.abs(p.y - q.y) };
        if (item.type === 'box') page.drawRectangle({ ...box, borderColor: color, borderWidth: item.thick || 2, borderOpacity: opacity });
        else page.drawRectangle({ ...box, color, ...(item.type === 'highlight' ? { blendMode: 'Multiply' } : {}) });
      }
    }
  }
  return { files: [pdfFile(`${baseName(file)}_${ending}.pdf`, await pdf.save())], message: `Saved with your changes on ${plural(used.size, 'page')}.` };
};
export const edit = ([file], { items }) => placeItems(file, items, 'edited');
export const sign = ([file], { items }) => placeItems(file, items, 'signed');

export const watermark = async ([file], { wmKind, wmImage, wmImageSize, wmText, wmSize, wmColor, wmOpacity, wmPosition, pageRange }) => {
  const picture = wmKind === 'image';
  if (picture && !wmImage) throw new Error('Choose the logo or picture first.');
  if (!picture && !wmText.trim()) throw new Error('Type the watermark text first.');
  const pdf = await loadPdf(file);
  const pages = pdf.getPages();
  const targets = parsePages(pageRange, pages.length);
  const size = Number(wmSize) || 48;
  const opacity = Number(wmOpacity) / 100;
  const image = picture ? await embedPicture(pdf, wmImage) : null;
  const stamp = picture ? null : await prepareText(pdf, wmText, { size, color: wmColor, bold: true, opacity });
  for (const i of targets) {
    const view = visiblePage(pages[i]);
    const width = picture ? (view.width * Number(wmImageSize)) / 100 : stamp.width;
    const height = picture ? (width * image.height) / image.width : size;
    const place = (cx, cy, tilt) => {
      const a = (tilt * Math.PI) / 180;
      const [dx, dy] = [width / 2, picture ? height / 2 : size * 0.35];
      const at = view.point(cx - dx * Math.cos(a) + dy * Math.sin(a), cy - dx * Math.sin(a) - dy * Math.cos(a));
      if (picture) pages[i].drawImage(image, { ...at, width, height, rotate: degrees(view.angle + tilt), opacity });
      else stamp.draw(pages[i], at, view.angle + tilt);
    };
    const edge = picture ? height / 2 + 24 : size;
    if (wmPosition === 'tile') {
      const [stepX, stepY] = [width * 0.9 + height, width * 0.55 + height * 1.5];
      for (let y = stepY / 2; y < view.height + stepY / 2; y += stepY) for (let x = stepX / 2; x < view.width + stepX / 2; x += stepX) place(x, y, 30);
    } else if (wmPosition === 'top') place(view.width / 2, view.height - edge, 0);
    else if (wmPosition === 'bottom') place(view.width / 2, edge, 0);
    else place(view.width / 2, view.height / 2, wmPosition === 'diagonal' ? 45 : 0);
  }
  return { files: [pdfFile(`${baseName(file)}_watermarked.pdf`, await pdf.save())], message: `Watermark added to ${plural(targets.length, 'page')}.` };
};

export const rotate = async ([file], { rotateAngle, pageRange }) => {
  const pdf = await loadPdf(file);
  const pages = pdf.getPages();
  const targets = parsePages(pageRange, pages.length);
  for (const i of targets) pages[i].setRotation(degrees((((pages[i].getRotation().angle + Number(rotateAngle)) % 360) + 360) % 360));
  return { files: [pdfFile(`${baseName(file)}_rotated.pdf`, await pdf.save())], message: `Turned ${plural(targets.length, 'page')}.` };
};

export const pageNumbers = async ([file], { pnPosition, pnFormat, pnStart, pnSize, pageRange, at }) => {
  const pdf = await loadPdf(file);
  const pages = pdf.getPages();
  const targets = parsePages(pageRange, pages.length);
  const size = Number(pnSize) || 10;
  // `at` is set for the preview, which holds one page of a longer file
  const last = Number(pnStart) + (at ? at.numbered : targets.length) - 1;
  const first = Number(pnStart) + (at ? at.place : 0);
  const [vertical, side] = pnPosition.split('-');
  for (const [n, i] of targets.entries()) {
    const label = pnFormat.replaceAll('{n}', first + n).replaceAll('{total}', last);
    const text = await prepareText(pdf, label, { size, color: '#404040' });
    const view = visiblePage(pages[i]);
    const x = side === 'left' ? 36 : side === 'right' ? view.width - text.width - 36 : (view.width - text.width) / 2;
    text.draw(pages[i], view.point(x, vertical === 'top' ? view.height - 24 - size * 0.7 : 24), view.angle);
  }
  return { files: [pdfFile(`${baseName(file)}_numbered.pdf`, await pdf.save())], message: `Numbered ${plural(targets.length, 'page')}.` };
};

/** Margins are measured from the page edges as seen on screen. */
export const crop = async ([file], { cropTop, cropBottom, cropLeft, cropRight, pageRange }) => {
  const pdf = await loadPdf(file);
  const pages = pdf.getPages();
  const targets = parsePages(pageRange, pages.length);
  const [t, b, l, r] = [cropTop, cropBottom, cropLeft, cropRight].map((v) => Math.max(0, Number(v) || 0));
  for (const i of targets) {
    const view = visiblePage(pages[i]);
    if (view.width - l - r < 20 || view.height - t - b < 20) throw new Error(`Those margins leave nothing of page ${i + 1}.`);
    const p = view.point(l, b);
    const q = view.point(view.width - r, view.height - t);
    const rect = [Math.min(p.x, q.x), Math.min(p.y, q.y), Math.abs(p.x - q.x), Math.abs(p.y - q.y)];
    pages[i].setCropBox(...rect);
  }
  return { files: [pdfFile(`${baseName(file)}_cropped.pdf`, await pdf.save())], message: `Cropped ${plural(targets.length, 'page')}. The trimmed part is hidden, not deleted; use Black out details for anything private.` };
};

const normal = (text) => text.normalize('NFC').toLowerCase();

const PATTERNS = {
  phone: /(?<!\d)(?:\+?91[\s-]?|0)?[6-9]\d{4}[\s-]?\d{5}(?!\d)/g,
  email: /[\w.+-]+@[\w-]+(?:\.[\w-]+)+/g,
  aadhaar: /(?<!\d)[2-9]\d{3}[\s-]?\d{4}[\s-]?\d{4}(?!\d)/g
};

/** Boxes (from the top left, in points) around every place where `term` is written. */
const findText = ({ words }, term) => {
  const wanted = normal(term).split(/\s+/).filter(Boolean);
  const boxes = [];
  if (!wanted.length) return boxes;
  for (let i = 0; i + wanted.length <= words.length; i++) {
    const hit = wanted.every((w, k) => {
      const text = normal(words[i + k].text);
      if (wanted.length === 1) return text.includes(w);
      return k === 0 ? text.endsWith(w) : k === wanted.length - 1 ? text.startsWith(w) : text === w;
    });
    // The whole word is covered, so no part of it can be read
    if (hit) for (let k = 0; k < wanted.length; k++) boxes.push(...words[i + k].boxes);
  }
  return boxes;
};

const findPattern = ({ words }, name) => {
  let text = '';
  const spans = words.map((w) => {
    const from = text.length;
    text += `${w.text} `;
    return [from, text.length - 1];
  });
  const hits = new Set();
  for (const m of text.matchAll(PATTERNS[name])) spans.forEach(([a, b], i) => { if (a < m.index + m[0].length && b > m.index) hits.add(i); });
  return [...hits].flatMap((i) => words[i].boxes);
};

const termsOf = ({ redactTerms, redactPatterns }) => [
  ...String(redactTerms || '').split('\n').map((t) => t.trim()).filter(Boolean).map((text) => ({ name: text, find: (words) => findText(words, text) })),
  ...(redactPatterns || []).map((p) => ({ name: { phone: 'phone numbers', email: 'email addresses', aadhaar: 'Aadhaar numbers' }[p], find: (words) => findPattern(words, p) }))
];
const widen = (h) => ({ x: h.x - 1.5, y: h.y - 1, w: h.w + 3, h: h.h + 2 });

/** What Redact would black out on one page because of the words typed, as parts of the page. */
export const redactMatches = async (page, opts) => {
  const terms = termsOf(opts);
  if (!terms.length) return [];
  const text = await readWords(page);
  return terms.flatMap((t) => t.find(text)).map(widen).map((b) => ({ x: b.x / text.width, y: b.y / text.height, w: b.w / text.width, h: b.h / text.height }));
};

/**
 * Real redaction. Each page with something to hide becomes a picture with the black boxes burnt in, and its old
 * text, pictures and notes are dropped from the file, so nothing can be copied from under a box.
 */
export const redact = async ([file], { redactBoxes, redactTerms, redactPatterns }, progress) => {
  const terms = termsOf({ redactTerms, redactPatterns });
  if (!redactBoxes?.length && !terms.length) throw new Error('Draw a box on the page, or type the text to black out.');
  const src = await loadPdf(file);
  const pages = src.getPages();
  let count = 0;
  let scanned = 0;
  const found = new Set();
  const changed = [];
  await withPages(file, async (page, index, total) => {
    progress?.(`Page ${index + 1} of ${total}`);
    const { width, height } = page.getViewport({ scale: 1 });
    const boxes = (redactBoxes || []).filter((b) => b.page === index).map((b) => ({ x: b.x * width, y: b.y * height, w: b.w * width, h: b.h * height }));
    if (terms.length) {
      const text = await readWords(page);
      if (!text.words.length) scanned += 1;
      for (const term of terms) {
        const hits = term.find(text);
        if (hits.length) found.add(term);
        boxes.push(...hits.map(widen));
      }
    }
    // A cropped page still holds the part outside the crop, which the search above cannot see
    const full = pages[index].getMediaBox();
    const seen = pages[index].getCropBox();
    const hidesSomething = full.width - seen.width > 1 || full.height - seen.height > 1;
    if (!boxes.length && !hidesSomething) return;
    count += boxes.length;
    const canvas = await renderPage(page, 200 / 72);
    const scale = canvas.width / width;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#000';
    for (const b of boxes) ctx.fillRect(Math.floor(b.x * scale), Math.floor(b.y * scale), Math.ceil(b.w * scale) + 1, Math.ceil(b.h * scale) + 1);
    changed.push({ index, width, height, bytes: await canvasToBytes(canvas, 'image/jpeg', 0.92) });
  });
  const note = scanned ? ` ${plural(scanned, 'page')} had no text to search (a scan or an empty page); draw boxes there if needed.` : '';
  if (!count) throw new Error(`That text was not found.${note}`);
  for (const c of changed) {
    const page = pages[c.index];
    for (const key of ['Contents', 'Resources', 'Annots', 'Metadata', 'Thumb', 'PieceInfo', 'B', 'AA', 'StructParents']) page.node.delete(PDFName.of(key));
    for (const key of ['CropBox', 'BleedBox', 'TrimBox', 'ArtBox']) page.node.delete(PDFName.of(key));
    page.setRotation(degrees(0));
    page.setMediaBox(0, 0, c.width, c.height);
    page.drawImage(await src.embedJpg(c.bytes), { x: 0, y: 0, width: c.width, height: c.height });
  }
  // Notes and form fields on other pages can repeat the hidden text, and copying to a new file drops everything unused
  for (const page of pages) page.node.delete(PDFName.of('Annots'));
  await src.flush();
  const out = await PDFDocument.create();
  for (const page of await out.copyPages(src, src.getPageIndices())) out.addPage(page);
  const missing = terms.filter((t) => !found.has(t)).map((t) => t.name);
  return {
    files: [pdfFile(`${baseName(file)}_redacted.pdf`, await out.save())],
    message: `Blacked out ${plural(count, 'place')} on ${plural(changed.length, 'page')}. The hidden content is removed from the file.${missing.length ? ` Not found: ${missing.join(', ')}.` : ''}${note} Look through the result before you send it.`
  };
};

export const protect = async ([file], { password, password2, allowPrinting, allowCopying, allowEditing }) => {
  if (!password) throw new Error('Type a password first.');
  if (password !== password2) throw new Error('The two passwords are not the same.');
  const pdf = await loadPdf(file);
  const owner = Array.from(crypto.getRandomValues(new Uint8Array(18)), (b) => b.toString(16).padStart(2, '0')).join('');
  pdf.encrypt({
    userPassword: password,
    // With limits on, the password opens the file but does not lift the limits
    ownerPassword: allowPrinting && allowCopying && allowEditing ? password : owner,
    permissions: {
      printing: allowPrinting ? 'highResolution' : false,
      copying: allowCopying,
      contentAccessibility: true,
      modifying: allowEditing,
      annotating: allowEditing,
      fillingForms: allowEditing,
      documentAssembly: allowEditing
    }
  });
  return { files: [pdfFile(`${baseName(file)}_protected.pdf`, await pdf.save())], message: 'Locked with AES-256. Keep the password safe: it cannot be recovered.' };
};

export const unlock = async ([file], { password }) => {
  const bytes = new Uint8Array(await file.arrayBuffer());
  let locked = false;
  try {
    await PDFDocument.load(bytes, { updateMetadata: false });
  } catch {
    locked = true;
  }
  if (!locked) throw new Error('This PDF has no password, so there is nothing to remove.');
  const src = await loadPdf(file, password);
  const out = await PDFDocument.create();
  for (const page of await out.copyPages(src, src.getPageIndices())) out.addPage(page);
  if (src.getTitle()) out.setTitle(src.getTitle());
  return { files: [pdfFile(`${baseName(file)}_unlocked.pdf`, await out.save())], message: 'Saved a copy without the password.' };
};

/* ------------------------------------------------------------------ forms */

export const readForm = async (file) => {
  const form = (await loadPdf(file)).getForm();
  return form.getFields().map((field) => {
    const kind = field.constructor.name;
    const base = { name: field.getName(), readOnly: field.isReadOnly() };
    if (field.setText) return { ...base, type: field.isMultiline() ? 'long' : 'text', value: field.getText() || '' };
    if (field.check) return { ...base, type: 'check', value: field.isChecked() };
    if (field.getOptions) {
      const selected = field.getSelected();
      return { ...base, type: 'choice', options: field.getOptions(), value: (Array.isArray(selected) ? selected[0] : selected) || '' };
    }
    return { ...base, type: 'other', kind, value: '' };
  });
};

export const fillForm = async ([file], { formValues, formFlatten }) => {
  const pdf = await loadPdf(file);
  const form = pdf.getForm();
  const fields = form.getFields();
  if (!fields.length) throw new Error('This PDF has no form fields. Use Write and mark to type on it.');
  let filled = 0;
  let western = true;
  for (const field of fields) {
    const value = formValues?.[field.getName()];
    if (value === undefined || field.isReadOnly()) continue;
    if (field.setText) {
      field.setText(value || undefined);
      if (!isPdfFontText(String(value || '').replace(/\s/g, ' '))) western = false;
    } else if (field.check) value ? field.check() : field.uncheck();
    else if (field.select && value) field.select(value);
    else continue;
    filled += 1;
  }
  if (!western) {
    if (formFlatten) throw new Error('Malayalam text cannot be locked into the form. Untick "Lock the answers" and try again.');
    // The PDF viewer draws these answers itself with its own fonts
    form.acroForm.dict.set(PDFName.of('NeedAppearances'), PDFBool.True);
    return { files: [pdfFile(`${baseName(file)}_filled.pdf`, await pdf.save({ updateFieldAppearances: false }))], message: `Saved ${plural(filled, 'answer')}.` };
  }
  if (formFlatten) form.flatten();
  return { files: [pdfFile(`${baseName(file)}_filled.pdf`, await pdf.save())], message: `Saved ${plural(filled, 'answer')}${formFlatten ? ' and locked them' : ''}.` };
};

const plainName = (text) => String(text).toLowerCase().replace(/[^\p{L}\p{M}\p{N}]/gu, '');
export const matchColumns = (fields, headers) => Object.fromEntries(
  fields.filter((f) => f.type !== 'other' && !f.readOnly).map((f) => [f.name, headers.find((h) => plainName(h) && plainName(h) === plainName(f.name))]).filter(([, h]) => h)
);

/** One filled copy of the form for each row of a spreadsheet. `formColumns` says which column fills which field. */
export const fillMany = async ([file], { formRows, formColumns, formNameColumn, formValues, formFields, formFlatten }, progress) => {
  const columns = Object.entries(formColumns || {}).filter(([, h]) => h);
  if (!formRows?.length) throw new Error('Choose the Excel file first.');
  if (!columns.length) throw new Error('Choose a column for at least one field.');
  const files = [];
  for (const [i, row] of formRows.entries()) {
    progress?.(`Form ${i + 1} of ${formRows.length}`);
    const values = { ...formValues };
    for (const [name, header] of columns) {
      const field = formFields.find((f) => f.name === name);
      const value = String(row[header] ?? '').trim();
      if (field.type === 'choice' && value && !field.options.includes(value)) throw new Error(`Row ${i + 2}: "${value}" is not one of the choices for ${name}.`);
      values[name] = field.type === 'check' ? /^(yes|y|true|1|x|✓)$/i.test(value) : value;
    }
    const made = await fillForm([file], { formValues: values, formFlatten });
    const label = String(row[formNameColumn] ?? '').trim().replace(/[\\/:*?"<>|]+/g, '_').slice(0, 80);
    files.push({ ...made.files[0], name: `${label || `${baseName(file)}_${String(i + 1).padStart(String(formRows.length).length, '0')}`}.pdf` });
  }
  return { files, zipName: `${baseName(file)}_filled.zip`, message: `Filled ${plural(files.length, 'form')}.` };
};

export const exportForm = async (files, { formValues }) => {
  const XLSX = await import('xlsx');
  const names = Object.keys(formValues || {});
  if (!names.length) throw new Error('This PDF has no form fields.');
  const book = XLSX.utils.book_new();
  const show = (v) => (v === true ? 'Yes' : v === false ? 'No' : v);
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['Field', 'Value'], ...names.map((n) => [n, show(formValues[n])])]), 'Form data');
  return { files: [{ name: `${baseName(files[0])}_form_data.xlsx`, bytes: new Uint8Array(XLSX.write(book, { bookType: 'xlsx', type: 'array' })), type: XLSX_TYPE }], message: `Exported ${plural(names.length, 'field')}.` };
};

/* ------------------------------------------------------------------ compress and repair */

/** Opens a picture stored in a PDF: a JPEG, possibly wrapped in another encoding, or plain RGB or grey pixels. */
const readPicture = async (pdf, stream, space) => {
  const { dict } = stream;
  const filter = dict.lookup(PDFName.of('Filter'));
  const filters = filter instanceof PDFArray ? filter.asArray().map(String) : filter ? [String(filter)] : [];
  const last = filters[filters.length - 1];
  if (['/JPXDecode', '/JBIG2Decode', '/CCITTFaxDecode'].includes(last)) return null;
  let bytes = stream.getContents();
  const wrappers = last === '/DCTDecode' ? filters.slice(0, -1) : filters;
  if (wrappers.length) {
    if (/Predictor/.test(dict.lookup(PDFName.of('DecodeParms'))?.toString() || '')) return null;
    const outer = dict.clone(pdf.context);
    outer.set(PDFName.of('Filter'), pdf.context.obj(wrappers.map((f) => f.slice(1))));
    outer.delete(PDFName.of('DecodeParms'));
    bytes = decodePDFRawStream(PDFRawStream.of(outer, bytes)).decode();
  }
  if (last === '/DCTDecode') return createImageBitmap(new Blob([bytes], { type: 'image/jpeg' }), { imageOrientation: 'none' });
  const width = Number(dict.lookup(PDFName.of('Width'))?.toString());
  const height = Number(dict.lookup(PDFName.of('Height'))?.toString());
  const parts = space?.toString() === '/DeviceRGB' ? 3 : space?.toString() === '/DeviceGray' ? 1 : 0;
  if (!parts || dict.lookup(PDFName.of('BitsPerComponent'))?.toString() !== '8' || bytes.length < width * height * parts || width * height < 40000) return null;
  const pixels = new ImageData(width, height);
  for (let i = 0, k = 0; i < width * height; i++, k += parts) {
    pixels.data[i * 4] = bytes[k];
    pixels.data[i * 4 + 1] = bytes[parts === 3 ? k + 1 : k];
    pixels.data[i * 4 + 2] = bytes[parts === 3 ? k + 2 : k];
    pixels.data[i * 4 + 3] = 255;
  }
  return createImageBitmap(pixels);
};

const shrinkImages = async (pdf, { maxSide, quality }, progress) => {
  const images = pdf.context.enumerateIndirectObjects().filter(([, o]) => o instanceof PDFRawStream && o.dict.lookup(PDFName.of('Subtype'))?.toString() === '/Image');
  let n = 0;
  for (const [ref, stream] of images) {
    progress?.(`Picture ${++n} of ${images.length}`);
    const { dict } = stream;
    if (dict.has(PDFName.of('Decode')) || dict.lookup(PDFName.of('ImageMask')) === PDFBool.True) continue;
    const space = dict.lookup(PDFName.of('ColorSpace'));
    if (/CMYK|Separation|DeviceN|Indexed|Lab/.test(space?.toString() || '')) continue;
    if (space instanceof PDFArray && /ICCBased/.test(space.toString()) && space.lookup(1)?.dict?.lookup(PDFName.of('N'))?.toString() === '4') continue;
    const original = stream.getContents();
    let bitmap;
    try {
      bitmap = await readPicture(pdf, stream, space);
    } catch {
      continue; // a format the browser cannot open stays as it is
    }
    if (!bitmap) continue;
    const scale = Math.min(1, maxSide / Math.max(bitmap.width, bitmap.height));
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(bitmap.width * scale));
    canvas.height = Math.max(1, Math.round(bitmap.height * scale));
    canvas.getContext('2d').drawImage(bitmap, 0, 0, canvas.width, canvas.height);
    bitmap.close();
    const bytes = await canvasToBytes(canvas, 'image/jpeg', quality);
    if (bytes.length >= original.length * 0.95) continue;
    const next = dict.clone(pdf.context);
    next.set(PDFName.of('Width'), pdf.context.obj(canvas.width));
    next.set(PDFName.of('Height'), pdf.context.obj(canvas.height));
    next.set(PDFName.of('ColorSpace'), PDFName.of('DeviceRGB'));
    next.set(PDFName.of('BitsPerComponent'), pdf.context.obj(8));
    next.set(PDFName.of('Filter'), PDFName.of('DCTDecode'));
    next.delete(PDFName.of('DecodeParms'));
    pdf.context.assign(ref, PDFRawStream.of(next, bytes));
  }
};

export const kb = (n) => (n >= 1048576 ? `${(n / 1048576).toFixed(1)} MB` : `${Math.max(1, Math.round(n / 1024))} KB`);

const PICTURE_LEVELS = { light: { maxSide: 2200, quality: 0.8 }, medium: { maxSide: 1500, quality: 0.62 }, low: { maxSide: 1000, quality: 0.5 } };
const PAGE_LEVELS = { strong: { dpi: 110, quality: 0.55 }, stronger: { dpi: 90, quality: 0.42 }, strongest: { dpi: 72, quality: 0.32 } };

const squeeze = async (file, level, progress) => {
  if (PAGE_LEVELS[level]) {
    const { dpi, quality } = PAGE_LEVELS[level];
    const out = await PDFDocument.create();
    await withPages(file, async (page, index, total) => {
      progress?.(`Page ${index + 1} of ${total}`);
      const { width, height } = page.getViewport({ scale: 1 });
      await addPicturePage(out, await renderPage(page, dpi / 72), width, height, { quality });
    });
    return out.save();
  }
  const src = await loadPdf(file);
  await shrinkImages(src, PICTURE_LEVELS[level], progress);
  // Copying the pages leaves out anything the file no longer uses; forms need the original structure
  if (src.catalog.has(PDFName.of('AcroForm')) || src.catalog.has(PDFName.of('Outlines'))) return src.save();
  const out = await PDFDocument.create();
  for (const page of await out.copyPages(src, src.getPageIndices())) out.addPage(page);
  return out.save();
};

const alreadySmall = (message) => Object.assign(new Error(message), { alreadySmall: true });

export const compress = async ([file], { compressLevel, compressKB }, progress) => {
  let bytes;
  let level = compressLevel;
  let missed = '';
  if (level === 'kb') {
    const limit = Math.max(1, Number(compressKB) || 0) * 1024;
    if (file.size <= limit) throw alreadySmall(`This file is ${kb(file.size)}, which is already under ${kb(limit)}.`);
    for (const next of ['light', 'medium', 'low', 'strong', 'stronger', 'strongest']) {
      const made = await squeeze(file, next, (t) => progress?.(`Trying to get under ${kb(limit)}. ${t}`));
      if (!bytes || made.length < bytes.length) [bytes, level] = [made, next];
      if (bytes.length <= limit) break;
    }
    if (bytes.length > limit) missed = ` It could not get under ${kb(limit)}. Split it, or remove some pages.`;
  } else bytes = await squeeze(file, level, progress);
  if (bytes.length >= file.size * 0.98) {
    throw alreadySmall(`This file is already small (${kb(file.size)}), so no new copy was made.${PAGE_LEVELS[level] ? '' : ' "Smallest" may still help if it is a scan.'}${missed}`);
  }
  return {
    files: [pdfFile(`${baseName(file)}_compressed.pdf`, bytes)],
    warn: Boolean(missed),
    message: `${kb(file.size)} is now ${kb(bytes.length)} (${Math.round((1 - bytes.length / file.size) * 100)}% smaller).${PAGE_LEVELS[level] ? ' Pages are pictures now, so text cannot be selected.' : ''}${missed}`
  };
};

export const repair = async ([file], _opts, progress) => {
  const bytes = new Uint8Array(await file.arrayBuffer());
  let expected = 0;
  try {
    const doc = await openPdf(bytes);
    expected = doc.numPages;
    closePdf(doc);
  } catch (err) {
    if (/password/i.test(err.message)) throw err;
  }
  try {
    const src = await PDFDocument.load(bytes, { updateMetadata: false, throwOnInvalidObject: false });
    const out = await PDFDocument.create();
    for (const page of await out.copyPages(src, src.getPageIndices())) out.addPage(page);
    const saved = await out.save({ useObjectStreams: false });
    const check = await openPdf(saved);
    const pages = check.numPages;
    for (let i = 1; i <= pages; i++) await (await check.getPage(i)).getOperatorList();
    closePdf(check);
    if (pages > 0 && pages >= expected) return { files: [pdfFile(`${baseName(file)}_repaired.pdf`, saved)], message: `Rebuilt the file with ${plural(pages, 'page')}.` };
  } catch {
    // rebuild from what can still be drawn
  }
  if (!expected) throw new Error('No readable page is left in this file, so it cannot be repaired.');
  const out = await PDFDocument.create();
  await withPages(file, async (page, index, total) => {
    progress?.(`Saving page ${index + 1} of ${total}`);
    const { width, height } = page.getViewport({ scale: 1 });
    await addPicturePage(out, await renderPage(page, 200 / 72), width, height);
  });
  return { files: [pdfFile(`${baseName(file)}_repaired.pdf`, await out.save())], message: `The file was badly damaged. ${plural(expected, 'page')} saved as pictures.` };
};

/* ------------------------------------------------------------------ compare */

/** Words that are in one list but not the other, in order. */
const diffWords = (a, b) => {
  const [removed, added] = [new Set(), new Set()];
  let [start, endA, endB] = [0, a.length, b.length];
  while (start < endA && start < endB && a[start].text === b[start].text) start += 1;
  while (endA > start && endB > start && a[endA - 1].text === b[endB - 1].text) {
    endA -= 1;
    endB -= 1;
  }
  const [n, m] = [endA - start, endB - start];
  if (n * m > 9_000_000) {
    const inB = new Set(b.map((w) => w.text));
    const inA = new Set(a.map((w) => w.text));
    a.forEach((w, i) => !inB.has(w.text) && removed.add(i));
    b.forEach((w, i) => !inA.has(w.text) && added.add(i));
    return { removed, added };
  }
  const table = Array.from({ length: n + 1 }, () => new Uint16Array(m + 1));
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      table[i][j] = a[start + i].text === b[start + j].text ? table[i + 1][j + 1] + 1 : Math.max(table[i + 1][j], table[i][j + 1]);
    }
  }
  let [i, j] = [0, 0];
  while (i < n || j < m) {
    if (i < n && j < m && a[start + i].text === b[start + j].text) {
      i += 1;
      j += 1;
    } else if (j >= m || (i < n && table[i + 1][j] >= table[i][j + 1])) removed.add(start + i++);
    else added.add(start + j++);
  }
  return { removed, added };
};

/** Compares two PDFs page by page. Each page comes back as two pictures with the changed words marked. */
export const comparePdfs = async ([first, second], progress) => {
  const docs = [];
  try {
    for (const file of [first, second]) docs.push(await openPdf(await file.arrayBuffer()));
    const count = Math.max(docs[0].numPages, docs[1].numPages);
    const pages = [];
    for (let i = 1; i <= count; i++) {
      progress?.(`Page ${i} of ${count}`);
      const sides = [];
      for (const doc of docs) {
        if (i > doc.numPages) {
          sides.push(null);
          continue;
        }
        const page = await doc.getPage(i);
        sides.push({ canvas: await renderPage(page, 1.5), ...(await readWords(page)) });
        page.cleanup();
      }
      const { removed, added } = diffWords(sides[0]?.words || [], sides[1]?.words || []);
      let pictureChanged = false;
      if (sides[0] && sides[1] && !removed.size && !added.size) pictureChanged = picturesDiffer(sides[0].canvas, sides[1].canvas);
      const mark = (side, set, colour) => {
        if (!side) return null;
        const ctx = side.canvas.getContext('2d');
        const scale = side.canvas.width / side.width;
        ctx.fillStyle = colour;
        for (const k of set) for (const b of side.words[k].boxes) ctx.fillRect(b.x * scale, b.y * scale, b.w * scale, b.h * scale);
        return side.canvas.toDataURL('image/jpeg', 0.85);
      };
      pages.push({
        number: i,
        left: mark(sides[0], removed, 'rgba(239,68,68,0.35)'),
        right: mark(sides[1], added, 'rgba(34,197,94,0.35)'),
        removed: [...removed].sort((x, y) => x - y).map((k) => sides[0].words[k].text),
        added: [...added].sort((x, y) => x - y).map((k) => sides[1].words[k].text),
        pictureChanged,
        noText: Boolean(sides[0] && sides[1] && !sides[0].words.length && !sides[1].words.length)
      });
    }
    return pages;
  } finally {
    docs.forEach(closePdf);
  }
};

const picturesDiffer = (a, b) => {
  const size = 200;
  const read = (source) => {
    const c = document.createElement('canvas');
    c.width = size;
    c.height = size;
    const ctx = c.getContext('2d', { willReadFrequently: true });
    ctx.drawImage(source, 0, 0, size, size);
    return ctx.getImageData(0, 0, size, size).data;
  };
  const [x, y] = [read(a), read(b)];
  let changed = 0;
  for (let i = 0; i < x.length; i += 4) if (Math.abs(x[i] - y[i]) + Math.abs(x[i + 1] - y[i + 1]) + Math.abs(x[i + 2] - y[i + 2]) > 60) changed += 1;
  return changed > 8;
};

export const compareReport = (pages, names) => {
  const lines = [`Comparison of ${names[0]} and ${names[1]}`, ''];
  for (const p of pages) {
    if (!p.left || !p.right) lines.push(`Page ${p.number}: only in ${p.left ? names[0] : names[1]}`);
    else if (!p.removed.length && !p.added.length) lines.push(`Page ${p.number}: ${p.pictureChanged ? 'same words, but the page looks different' : 'no difference'}`);
    else {
      lines.push(`Page ${p.number}:`);
      if (p.removed.length) lines.push(`  Only in ${names[0]}: ${p.removed.join(' ')}`);
      if (p.added.length) lines.push(`  Only in ${names[1]}: ${p.added.join(' ')}`);
    }
  }
  return { files: [{ name: 'pdf_comparison.txt', bytes: new TextEncoder().encode(`\uFEFF${lines.join('\r\n')}`), type: 'text/plain' }], message: 'Saved the list of differences.' };
};


