/** Saves canvases as files: exact size limits in KB, and the print resolution written into the file. */
import { onColor, resizeCanvas } from './canvas.js';

export const sizeText = (bytes) => (bytes >= 1048576 ? `${(bytes / 1048576).toFixed(2)} MB` : `${Math.max(1, Math.round(bytes / 1024))} KB`);
export const extensionOf = (type) => ({ 'image/jpeg': 'jpg', 'image/webp': 'webp' }[type] || 'png');

const joined = (...parts) => {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  parts.forEach((p) => { out.set(p, at); at += p.length; });
  return out;
};

const crc32 = (bytes) => {
  let crc = ~0;
  for (const b of bytes) {
    crc ^= b;
    for (let k = 0; k < 8; k += 1) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1));
  }
  return ~crc >>> 0;
};

/** Writes dots per inch, so Word and print shops open the picture at its real size. */
export const withDpi = (bytes, type, dpi) => {
  if (type === 'image/jpeg' && bytes[0] === 0xff && bytes[1] === 0xd8) {
    const hasJfif = bytes[2] === 0xff && bytes[3] === 0xe0 && String.fromCharCode(...bytes.slice(6, 10)) === 'JFIF';
    const header = new Uint8Array([0xff, 0xe0, 0, 16, 0x4a, 0x46, 0x49, 0x46, 0, 1, 1, 1, dpi >> 8, dpi & 255, dpi >> 8, dpi & 255, 0, 0]);
    const rest = hasJfif ? 4 + bytes[4] * 256 + bytes[5] : 2;
    return joined(bytes.slice(0, 2), header, bytes.slice(rest));
  }
  if (type === 'image/png' && bytes[1] === 0x50) {
    const perMetre = Math.round(dpi / 0.0254);
    const body = new Uint8Array(13);
    body.set([0x70, 0x48, 0x59, 0x73]); // pHYs
    const view = new DataView(body.buffer);
    view.setUint32(4, perMetre);
    view.setUint32(8, perMetre);
    body[12] = 1;
    const frame = new Uint8Array(8);
    new DataView(frame.buffer).setUint32(0, 9);
    new DataView(frame.buffer).setUint32(4, crc32(body));
    return joined(bytes.slice(0, 33), frame.slice(0, 4), body, frame.slice(4), bytes.slice(33));
  }
  return bytes;
};

/** Adds an empty JPEG comment so a very small file reaches a form's smallest allowed size. */
export const padJpeg = (bytes, size) => {
  let out = bytes;
  while (out.length < size) {
    const length = Math.min(65533, Math.max(0, size - out.length - 4));
    const comment = new Uint8Array(length + 4).fill(0x20);
    comment.set([0xff, 0xfe, (length + 2) >> 8, (length + 2) & 255]);
    out = joined(out.slice(0, -2), comment, out.slice(-2));
  }
  return out;
};

const toBlob = (canvas, type, quality) =>
  new Promise((resolve, reject) => {
    canvas.toBlob((blob) => (blob ? resolve(blob) : reject(new Error('The picture is too large to save. Make it smaller first.'))), type, quality);
  });

/**
 * Returns { blob, type, quality, width, height, fits, note }.
 * With maxKB, the best quality that fits is used; `mayShrink` also allows fewer pixels when quality alone is not enough.
 */
export const encodeCanvas = async (canvas, { type = 'image/png', quality = 0.92, maxKB = 0, minKB = 0, background = '#ffffff', dpi = 0, mayShrink = false } = {}) => {
  const max = maxKB ? maxKB * 1000 : Infinity; // some forms count 1000 bytes as a KB, some 1024: fit both
  const min = minKB ? minKB * 1024 : 0;
  const reserve = dpi ? 40 : 0;
  let source = type === 'image/jpeg' ? onColor(canvas, background) : canvas;
  const notes = [];
  let used = quality;
  let blob = await toBlob(source, type, maxKB && type !== 'image/png' ? 0.95 : quality);
  if (maxKB) used = 0.95;

  for (let step = 0; step < 12 && blob.size + reserve > max; step += 1) {
    if (type !== 'image/png') {
      let lo = 0.35;
      let hi = 0.95;
      let best = null;
      const floor = await toBlob(source, type, lo);
      if (floor.size + reserve <= max) {
        best = floor;
        used = lo;
        for (let i = 0; i < 6; i += 1) {
          const mid = (lo + hi) / 2;
          const attempt = await toBlob(source, type, mid);
          if (attempt.size + reserve <= max) {
            best = attempt;
            used = mid;
            lo = mid;
          } else hi = mid;
        }
      }
      blob = best || floor;
      if (best) break;
      used = lo;
    }
    if (!mayShrink) break;
    const scale = Math.min(0.9, Math.sqrt(max / blob.size) * 0.98);
    if (source.width * scale < 16 || source.height * scale < 16) break;
    source = resizeCanvas(source, source.width * scale, source.height * scale);
    blob = await toBlob(source, type, type === 'image/png' ? undefined : 0.95);
    used = 0.95;
  }
  if (source.width !== canvas.width) notes.push(`Made smaller, ${source.width} × ${source.height} px, to fit the limit`);

  const actual = blob.type || type; // Safari cannot write WebP and gives PNG instead
  if (actual !== type) notes.push('This browser cannot save WebP, so it is a PNG');
  let bytes = new Uint8Array(await blob.arrayBuffer());
  if (dpi) bytes = withDpi(bytes, actual, dpi);
  if (bytes.length < min && actual === 'image/jpeg') {
    bytes = padJpeg(bytes, min);
    notes.push(`Filled up to ${minKB} KB. The picture itself is not changed`);
  }
  const fits = bytes.length <= max && bytes.length >= min;
  if (bytes.length > max) notes.push(type === 'image/png' ? 'PNG cannot be made smaller this way. Choose JPG' : 'Too large even at low quality. Use fewer pixels');
  if (bytes.length < min) notes.push(`Smaller than ${minKB} KB. Only JPG can be filled up`);
  return { blob: new Blob([bytes], { type: actual }), type: actual, quality: used, width: source.width, height: source.height, fits, note: notes.join('. ') };
};

export const saveBlob = (blob, name) => {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
};
