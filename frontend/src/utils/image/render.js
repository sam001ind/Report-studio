/**
 * One function per tool: takes a picture and the tool's settings, returns a new picture. The same function draws
 * the live preview (on a smaller copy), the final result, and every picture of a batch, so all three match.
 * Positions and sizes are parts of the picture (0 to 1), which keeps them right at any resolution.
 */
import { boxBlur, clamp, context, copyCanvas, cropCanvas, fromPixels, makeCanvas, onColor, pixelsOf, resizeCanvas, shrinkToFit, tooLarge } from './canvas.js';
import { cleanSignature, inkBounds, looksLikePaper } from './signature.js';
import { layoutSheet } from './presets.js';

const vision = () => import('./vision.js');
const FONT = 'Inter, "Noto Sans Malayalam", "Malayalam Sangam MN", "Nirmala UI", system-ui, sans-serif';

/* ---------- Background ---------- */

const keyOut = (canvas, { mode, picked, tolerance, softness }) => {
  const image = pixelsOf(canvas);
  const d = image.data;
  const target = picked || [d[0], d[1], d[2]];
  const limit = mode === 'green' ? 110 - tolerance : tolerance * 2.2;
  const soft = Math.max(1, softness);
  for (let i = 0; i < d.length; i += 4) {
    const beyond = mode === 'green'
      ? Math.max(10, limit) - (d[i + 1] - Math.max(d[i], d[i + 2]))
      : Math.hypot(d[i] - target[0], d[i + 1] - target[1], d[i + 2] - target[2]) - limit;
    d[i + 3] = Math.round(d[i + 3] * clamp(beyond / soft, 0, 1));
  }
  return fromPixels(image);
};

const strokePath = (ctx, stroke, canvas) => {
  ctx.lineCap = 'round';
  ctx.lineJoin = 'round';
  ctx.lineWidth = Math.max(1, stroke.size * Math.max(canvas.width, canvas.height));
  ctx.beginPath();
  stroke.points.forEach(([x, y], i) => ctx[i ? 'lineTo' : 'moveTo'](x * canvas.width, y * canvas.height));
  if (stroke.points.length === 1) ctx.lineTo(stroke.points[0][0] * canvas.width + 0.01, stroke.points[0][1] * canvas.height);
  ctx.stroke();
};

/** Brush marks: 'erase' clears, 'restore' brings the original picture back. */
const applyStrokes = (canvas, source, strokes) => {
  const ctx = context(canvas);
  strokes.forEach((stroke) => {
    if (stroke.kind === 'erase') {
      ctx.globalCompositeOperation = 'destination-out';
      strokePath(ctx, stroke, canvas);
      ctx.globalCompositeOperation = 'source-over';
      return;
    }
    const patch = makeCanvas(canvas.width, canvas.height);
    const pctx = context(patch);
    strokePath(pctx, stroke, canvas);
    pctx.globalCompositeOperation = 'source-in';
    pctx.drawImage(source, 0, 0);
    ctx.drawImage(patch, 0, 0);
  });
};

export const guessBackground = (canvas) => (looksLikePaper(pixelsOf(shrinkToFit(canvas, 300))) ? 'signature' : 'person');

const cutCache = new WeakMap(); // the last cut of each picture, so brushing does not start over at every move

const renderBackground = async (source, p, { preview } = {}) => {
  const mode = p.mode === 'auto' ? guessBackground(source) : p.mode;
  const key = JSON.stringify([mode, p.edge, p.tolerance, p.softness, p.ink, p.despeckle, p.picked]);
  let out = cutCache.get(source)?.key === key ? cutCache.get(source).canvas : null;
  if (!out) {
    if (mode === 'person') out = await (await vision()).cutOutPerson(source, p.edge);
    else if (mode === 'signature') out = fromPixels(cleanSignature(pixelsOf(source), p));
    else out = keyOut(source, { ...p, mode });
    if (preview) cutCache.set(source, { key, canvas: out });
  }
  if (p.strokes.length) {
    out = copyCanvas(out);
    applyStrokes(out, source, p.strokes);
  }
  const info = { mode };
  if (mode === 'signature' && p.trim) {
    const box = inkBounds(pixelsOf(out), Math.round(Math.max(out.width, out.height) * 0.012));
    if (!box) throw new Error('No ink was found. Lower "How dark ink must be", or choose another way.');
    info.outline = { x: box.x / out.width, y: box.y / out.height, w: box.w / out.width, h: box.h / out.height };
    if (!preview) out = cropCanvas(out, box.x, box.y, box.w, box.h);
  }
  return { canvas: p.fill === 'none' ? out : onColor(out, p.fill), info };
};

/* ---------- Photo or signature for a form ---------- */

const stripHeight = (p) => {
  const lines = [p.stripName, p.stripDate].filter(Boolean).length;
  return lines ? Math.round(p.h * (lines === 2 ? 0.17 : 0.1)) : 0;
};

/** Keeps the photo over the whole frame. With a plain background only the space above the head may be empty. */
const holdFrame = (frame, source, area, freeTop) => {
  const cover = Math.max(area.w / source.width, area.h / source.height);
  const scale = cover * frame.zoom;
  const halfW = area.w / scale / source.width / 2;
  const halfH = area.h / scale / source.height / 2;
  return {
    ...frame,
    cx: halfW >= 0.5 ? 0.5 : clamp(frame.cx, halfW, 1 - halfW),
    cy: halfH >= 0.5 ? 1 - halfH : clamp(frame.cy, freeTop ? halfH - 0.5 : halfH, 1 - halfH)
  };
};

const faceFrame = (face, source, area) => {
  const faceH = face.h * source.height;
  const head = faceH * 1.65; // the finder marks brow to chin; hair and crown come on top
  const scale = (area.h * 0.66) / head;
  const cover = Math.max(area.w / source.width, area.h / source.height);
  const crown = face.y * source.height - faceH * 0.5;
  return {
    zoom: clamp(scale / cover, 1, 8),
    cx: face.x + face.w / 2,
    cy: (crown - (area.h * 0.11) / scale + area.h / scale / 2) / source.height
  };
};

const inkCache = new WeakMap();
const cleanedInk = (source, p) => {
  const key = `${p.tolerance}|${p.ink}`;
  const known = inkCache.get(source);
  if (known?.key === key) return known.canvas;
  const small = shrinkToFit(source, 2200);
  const image = cleanSignature(pixelsOf(small), { tolerance: p.tolerance, ink: p.ink });
  const box = inkBounds(image);
  if (!box) throw new Error('No signature was found. Move "How dark ink must be" to the left.');
  const canvas = cropCanvas(fromPixels(image), box.x, box.y, box.w, box.h);
  inkCache.set(source, { key, canvas });
  return canvas;
};

const fitText = (ctx, text, width, size, weight = 600) => {
  let px = size;
  ctx.font = `${weight} ${px}px ${FONT}`;
  while (px > 6 && ctx.measureText(text).width > width) {
    px -= 0.5;
    ctx.font = `${weight} ${px}px ${FONT}`;
  }
};

/** `frame` is how the person placed the photo, or null to place it automatically. */
export const renderForm = async (source, p, { frame = null } = {}) => {
  const strip = p.kind === 'photo' ? stripHeight(p) : 0;
  const area = { w: p.w, h: p.h - strip };
  const out = makeCanvas(p.w, p.h);
  const ctx = context(out);
  const info = { area: { w: 1, h: area.h / p.h } };
  let photo = source;
  let used;
  if (p.kind === 'signature') {
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, p.w, p.h);
    if (p.clean) photo = cleanedInk(source, p);
    used = frame || { cx: 0.5, cy: 0.5, zoom: 1 };
    const scale = Math.min(area.w / photo.width, area.h / photo.height) * (p.clean ? 0.88 : 1) * used.zoom;
    const small = resizeCanvas(photo, Math.max(1, photo.width * scale), Math.max(1, photo.height * scale));
    ctx.drawImage(small, area.w / 2 - used.cx * small.width, area.h / 2 - used.cy * small.height);
    info.step = { x: 1 / small.width, y: 1 / small.height };
  } else {
    const plain = p.background !== 'keep';
    ctx.fillStyle = plain ? p.background : '#ffffff';
    ctx.fillRect(0, 0, p.w, p.h);
    const { cutOutPerson, findFaces } = plain || !frame || p.batch ? await vision() : {};
    if (!frame || p.batch) {
      // Without the face finder the photo is still usable: it starts in the middle
      const faces = await findFaces(source).catch(() => []);
      info.faces = faces.length;
      used = frame || (faces.length ? faceFrame(faces[0], source, area) : { cx: 0.5, cy: 0.5, zoom: 1 });
    } else used = frame;
    if (plain) photo = await cutOutPerson(source, p.edge, true);
    used = holdFrame(used, source, area, plain);
    const scale = Math.max(area.w / source.width, area.h / source.height) * used.zoom;
    // Shrink in steps first: one big jump makes small photos look jagged
    const scaled = scale < 0.5 ? resizeCanvas(photo, photo.width * scale, photo.height * scale) : photo;
    const k = (scale * photo.width) / scaled.width;
    ctx.save();
    ctx.beginPath();
    ctx.rect(0, 0, area.w, area.h);
    ctx.clip();
    ctx.drawImage(scaled, area.w / 2 - used.cx * scaled.width * k, area.h / 2 - used.cy * scaled.height * k, scaled.width * k, scaled.height * k);
    ctx.restore();
    info.step = { x: 1 / (source.width * scale), y: 1 / (source.height * scale) };
    info.blurry = scale > 1.6;
  }
  if (strip) {
    const lines = [p.stripName, p.stripDate].filter(Boolean);
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, area.h, p.w, strip);
    ctx.fillStyle = '#000000';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    const line = strip / (lines.length + 0.25);
    lines.forEach((text, i) => {
      fitText(ctx, text, p.w * 0.95, line * 0.82);
      ctx.fillText(text, p.w / 2, area.h + line * (i + 0.62));
    });
  }
  info.frame = used;
  return { canvas: out, info };
};

/* ---------- Crop, rotate, straighten ---------- */

const orient = (source, { turns, flipH, flipV }) => {
  if (!turns && !flipH && !flipV) return source;
  const swap = turns % 2 === 1;
  const out = makeCanvas(swap ? source.height : source.width, swap ? source.width : source.height);
  const ctx = context(out);
  ctx.translate(out.width / 2, out.height / 2);
  ctx.scale(flipH ? -1 : 1, flipV ? -1 : 1);
  ctx.rotate((turns * Math.PI) / 2);
  ctx.drawImage(source, -source.width / 2, -source.height / 2);
  return out;
};

/** Turns by a few degrees and enlarges just enough to leave no empty corners. */
const straighten = (source, angle) => {
  if (!angle) return source;
  const rad = (Math.abs(angle) * Math.PI) / 180;
  const { width: w, height: h } = source;
  const grow = Math.max(Math.cos(rad) + (h / w) * Math.sin(rad), Math.cos(rad) + (w / h) * Math.sin(rad));
  const out = makeCanvas(w, h);
  const ctx = context(out);
  ctx.translate(w / 2, h / 2);
  ctx.rotate((angle * Math.PI) / 180);
  ctx.scale(grow, grow);
  ctx.drawImage(source, -w / 2, -h / 2);
  return out;
};

const renderCrop = (source, p, { preview } = {}) => {
  const turned = straighten(orient(source, p), p.angle);
  const info = { ratio: turned.width / turned.height };
  if (preview || !p.box) return { canvas: turned === source ? copyCanvas(source) : turned, info };
  const { x, y, w, h } = p.box;
  return { canvas: cropCanvas(turned, x * turned.width, y * turned.height, Math.max(1, w * turned.width), Math.max(1, h * turned.height)), info };
};

/* ---------- Light and colour ---------- */

const levels = (d) => {
  const counts = new Uint32Array(256);
  let n = 0;
  for (let i = 0; i < d.length; i += 4) {
    if (d[i + 3] < 30) continue;
    counts[Math.round(d[i] * 0.3 + d[i + 1] * 0.59 + d[i + 2] * 0.11)] += 1;
    n += 1;
  }
  const at = (part) => {
    let sum = 0;
    for (let v = 0; v < 256; v += 1) {
      sum += counts[v];
      if (sum >= n * part) return v;
    }
    return 255;
  };
  const [lo, hi] = [at(0.005), at(0.995)];
  return hi - lo < 30 ? [0, 255] : [Math.min(lo, 70), Math.max(hi, 185)];
};

const channels = (d) => [0, 1, 2].map((c) => Float32Array.from({ length: d.length / 4 }, (_, i) => d[i * 4 + c]));

const renderAdjust = (source, p) => {
  const image = pixelsOf(source);
  const d = image.data;
  const { width: w, height: h } = source;
  const [lo, hi] = p.auto ? levels(d) : [0, 255];
  const curve = new Float32Array(256);
  for (let v = 0; v < 256; v += 1) {
    let x = clamp((v - lo) / (hi - lo), 0, 1);
    if (p.shadows) x += (p.shadows / 100) * 0.5 * x * (1 - x) ** 2 * 2.6;
    x = (x * (1 + p.brightness / 100) - 0.5) * (1 + p.contrast / 100) + 0.5;
    curve[v] = x * 255;
  }
  const sat = p.look === 'grey' || p.look === 'scan' ? 0 : 1 + p.saturation / 100;
  const warm = p.warmth * 0.35;
  for (let i = 0; i < d.length; i += 4) {
    let r = curve[d[i]] + warm;
    let g = curve[d[i + 1]];
    let b = curve[d[i + 2]] - warm;
    const grey = r * 0.3 + g * 0.59 + b * 0.11;
    r = grey + (r - grey) * sat;
    g = grey + (g - grey) * sat;
    b = grey + (b - grey) * sat;
    if (p.look === 'sepia') [r, g, b] = [r * 0.393 + g * 0.769 + b * 0.189, r * 0.349 + g * 0.686 + b * 0.168, r * 0.272 + g * 0.534 + b * 0.131];
    d[i] = r;
    d[i + 1] = g;
    d[i + 2] = b;
  }
  const side = Math.max(w, h);
  if (p.look === 'scan') {
    // Like a photocopy: each spot is compared with the brightness around it, so shadows on the page go away
    const [grey] = channels(d);
    const around = boxBlur(grey, w, h, side / 24);
    for (let p2 = 0, i = 0; p2 < grey.length; p2 += 1, i += 4) {
      const v = clamp((grey[p2] / Math.max(1, around[p2]) - 0.62) / 0.3, 0, 1) * 255;
      d[i] = v;
      d[i + 1] = v;
      d[i + 2] = v;
    }
  }
  if (p.sharpen || p.soften) {
    const radius = p.soften ? (p.soften / 100) * side * 0.012 : side / 1400;
    const amount = p.sharpen / 45;
    channels(d).forEach((channel, c) => {
      const blurred = boxBlur(channel, w, h, radius);
      for (let k = 0, i = c; k < channel.length; k += 1, i += 4) {
        d[i] = p.soften ? blurred[k] : channel[k] + (channel[k] - blurred[k]) * amount;
      }
    });
  }
  return { canvas: fromPixels(image), info: {} };
};

/* ---------- Size ---------- */

/** The new size in pixels for a picture of w × h. */
export const resizeTarget = (p, w, h) => {
  if (p.mode === 'percent') return [Math.round((w * p.percent) / 100), Math.round((h * p.percent) / 100)];
  const width = Number(p.w) || 0;
  const height = Number(p.h) || 0;
  if (!p.lock) return [width || w, height || h];
  if (!width && !height) return [w, h];
  return p.last === 'h' && height ? [Math.round((height / h) * w), height] : [width, Math.round((width / w) * h)];
};

const renderResize = (source, p, { preview, full } = {}) => {
  const [w, h] = resizeTarget(p, full?.width || source.width, full?.height || source.height);
  if (!(w >= 1 && h >= 1)) throw new Error('Type a width or height first.');
  if (tooLarge(w, h)) throw new Error(`${w} × ${h} px is too large for the browser. Choose a smaller size.`);
  const scale = preview ? Math.min(1, 1600 / Math.max(w, h)) : 1;
  let out = resizeCanvas(source, w * scale, h * scale);
  if (p.crisp && w > (full?.width || source.width)) {
    out = renderAdjust(out, { brightness: 0, contrast: 0, saturation: 0, warmth: 0, shadows: 0, sharpen: 40, soften: 0, look: 'none', auto: false }).canvas;
  }
  return { canvas: out, info: { size: [w, h] } };
};

/* ---------- Straighten a page photographed at an angle ---------- */

const solve = (m) => {
  const n = m.length;
  for (let i = 0; i < n; i += 1) {
    let pivot = i;
    for (let r = i + 1; r < n; r += 1) if (Math.abs(m[r][i]) > Math.abs(m[pivot][i])) pivot = r;
    [m[i], m[pivot]] = [m[pivot], m[i]];
    if (Math.abs(m[i][i]) < 1e-9) return null;
    for (let r = 0; r < n; r += 1) {
      if (r === i) continue;
      const f = m[r][i] / m[i][i];
      for (let c = i; c <= n; c += 1) m[r][c] -= f * m[i][c];
    }
  }
  return m.map((row, i) => row[n] / row[i]);
};

/** The eight numbers that send a w × h page onto four corners (top-left, top-right, bottom-right, bottom-left). */
export const pageToCorners = (w, h, corners) => {
  const rows = [];
  [[0, 0], [w, 0], [w, h], [0, h]].forEach(([x, y], i) => {
    const [u, v] = corners[i];
    rows.push([x, y, 1, 0, 0, 0, -u * x, -u * y, u], [0, 0, 0, x, y, 1, -v * x, -v * y, v]);
  });
  return solve(rows);
};

const PAGE_RATIOS = { a4: 210 / 297, card: 85.6 / 54 };

const renderFlatten = (source, p, { preview } = {}) => {
  if (preview) return { canvas: copyCanvas(source), info: {} };
  const corners = p.corners.map(([x, y]) => [x * source.width, y * source.height]);
  const side = (a, b) => Math.hypot(corners[a][0] - corners[b][0], corners[a][1] - corners[b][1]);
  let w = Math.max(side(0, 1), side(3, 2));
  let h = Math.max(side(0, 3), side(1, 2));
  const known = PAGE_RATIOS[p.shape];
  // The page can be lying on its side: use the direction the corners show
  if (known) h = w / ((known < 1) === (w < h) ? known : 1 / known);
  const shrink = Math.min(1, 4000 / Math.max(w, h));
  w = Math.max(1, Math.round(w * shrink));
  h = Math.max(1, Math.round(h * shrink));
  const m = pageToCorners(w, h, corners);
  if (!m) throw new Error('Put the four dots on the four corners of the page.');
  const from = pixelsOf(source);
  const image = new ImageData(w, h);
  const [sw, sh, s, d] = [source.width, source.height, from.data, image.data];
  for (let y = 0, i = 0; y < h; y += 1) {
    for (let x = 0; x < w; x += 1, i += 4) {
      const z = m[6] * (x + 0.5) + m[7] * (y + 0.5) + 1;
      const u = clamp((m[0] * (x + 0.5) + m[1] * (y + 0.5) + m[2]) / z - 0.5, 0, sw - 1);
      const v = clamp((m[3] * (x + 0.5) + m[4] * (y + 0.5) + m[5]) / z - 0.5, 0, sh - 1);
      const x0 = Math.floor(u);
      const y0 = Math.floor(v);
      const fx = u - x0;
      const fy = v - y0;
      const a = (y0 * sw + x0) * 4;
      const b = x0 + 1 < sw ? a + 4 : a;
      const c = y0 + 1 < sh ? a + sw * 4 : a;
      const e = c + (b - a);
      for (let k = 0; k < 4; k += 1) d[i + k] = (s[a + k] * (1 - fx) + s[b + k] * fx) * (1 - fy) + (s[c + k] * (1 - fx) + s[e + k] * fx) * fy;
    }
  }
  return { canvas: fromPixels(image), info: {} };
};

/* ---------- Hide, watermark, caption, place ---------- */

const renderHide = (source, p) => {
  const out = copyCanvas(source);
  const ctx = context(out);
  p.areas.forEach((a) => {
    const x = Math.floor(a.x * out.width);
    const y = Math.floor(a.y * out.height);
    const w = Math.max(1, Math.ceil(a.w * out.width));
    const h = Math.max(1, Math.ceil(a.h * out.height));
    if (p.style === 'black') {
      ctx.fillStyle = '#000';
      ctx.fillRect(x, y, w, h);
      return;
    }
    // Averages the area into a few large blocks first, so the details are gone and cannot be sharpened back
    const across = Math.round(14 - (p.strength / 100) * 11);
    const block = Math.max(w, h) / across;
    const tiny = resizeCanvas(cropCanvas(source, x, y, w, h), Math.ceil(w / block), Math.ceil(h / block));
    ctx.imageSmoothingEnabled = p.style === 'blur';
    ctx.drawImage(tiny, x, y, w, h);
    ctx.imageSmoothingEnabled = true;
  });
  return { canvas: out, info: {} };
};

const renderWatermark = (source, p) => {
  const out = copyCanvas(source);
  const text = p.text.trim();
  if (!text) return { canvas: out, info: {} };
  const ctx = context(out);
  const size = Math.max(6, (p.size / 100) * out.width);
  ctx.globalAlpha = p.opacity / 100;
  ctx.fillStyle = p.color;
  ctx.font = `700 ${size}px ${FONT}`;
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  const width = ctx.measureText(text).width;
  if (p.tile) {
    ctx.translate(out.width / 2, out.height / 2);
    ctx.rotate((p.angle * Math.PI) / 180);
    const reach = Math.hypot(out.width, out.height) / 2 + width;
    const [stepX, stepY] = [width + size * 1.5, size * 3];
    for (let y = -Math.ceil(reach / stepY) * stepY; y <= reach; y += stepY) {
      for (let x = -Math.ceil(reach / stepX) * stepX; x <= reach; x += stepX) ctx.fillText(text, x, y);
    }
  } else {
    ctx.translate(p.x * out.width, p.y * out.height);
    ctx.rotate((p.angle * Math.PI) / 180);
    ctx.fillText(text, 0, 0);
  }
  return { canvas: out, info: {} };
};

const wrapCaption = (ctx, text, width) => {
  const lines = [''];
  text.split(/\s+/).forEach((word) => {
    const next = `${lines[lines.length - 1]} ${word}`.trim();
    if (ctx.measureText(next).width <= width || !lines[lines.length - 1]) lines[lines.length - 1] = next;
    else lines.push(word);
  });
  return lines;
};

const renderCaption = (source, p) => {
  const out = copyCanvas(source);
  const ctx = context(out);
  const size = (p.size / 100) * out.width;
  ctx.font = `900 ${size}px Impact, "Arial Black", ${FONT}`;
  ctx.fillStyle = '#ffffff';
  ctx.strokeStyle = '#000000';
  ctx.lineWidth = Math.max(2, size * 0.1);
  ctx.lineJoin = 'round';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  const draw = (text, top) => {
    if (!text.trim()) return;
    const lines = wrapCaption(ctx, p.capitals ? text.toUpperCase() : text, out.width * 0.92);
    lines.forEach((line, i) => {
      const y = top ? size * (0.8 + i * 1.15) : out.height - size * (0.8 + (lines.length - 1 - i) * 1.15);
      ctx.strokeText(line, out.width / 2, y);
      ctx.fillText(line, out.width / 2, y);
    });
  };
  draw(p.top, true);
  draw(p.bottom, false);
  return { canvas: out, info: {} };
};

const stampCache = new WeakMap();
const renderPlace = (source, p, { preview } = {}) => {
  if (preview || !p.image || !p.box) return { canvas: copyCanvas(source), info: {} };
  const out = copyCanvas(source);
  const ctx = context(out);
  const { x, y, w, h } = p.box;
  ctx.globalAlpha = p.opacity / 100;
  ctx.translate((x + w / 2) * out.width, (y + h / 2) * out.height);
  ctx.rotate((p.angle * Math.PI) / 180);
  ctx.drawImage(stampOf(p), (-w / 2) * out.width, (-h / 2) * out.height, w * out.width, h * out.height);
  return { canvas: out, info: {} };
};

/** The picture being placed, with its white paper taken away when asked. */
export function stampOf(p) {
  if (!p.image || !p.dropPaper) return p.image;
  if (!stampCache.has(p.image)) {
    const small = shrinkToFit(p.image, 2200);
    const image = cleanSignature(pixelsOf(small), {});
    const box = inkBounds(image, 2);
    stampCache.set(p.image, box ? cropCanvas(fromPixels(image), box.x, box.y, box.w, box.h) : p.image);
  }
  return stampCache.get(p.image);
}

/* ---------- Made from several pictures ---------- */

export const renderCombine = (canvases, p, { side = 6000 } = {}) => {
  if (!canvases.length) throw new Error('Open the pictures you want to join.');
  const cols = p.direction === 'down' ? 1 : p.direction === 'across' ? canvases.length : clamp(p.columns, 1, canvases.length);
  const down = cols === 1;
  const cellW = Math.max(...canvases.map((c) => c.width));
  const rows = [];
  for (let i = 0; i < canvases.length; i += cols) rows.push(canvases.slice(i, i + cols));
  const gap = (p.gap / 100) * cellW;
  const placed = [];
  let y = gap;
  let width = 0;
  rows.forEach((row) => {
    // Pictures in one row get the same height; in one column, the same width
    const rowH = down ? 0 : Math.max(...row.map((c) => c.height));
    let x = gap;
    let used = rowH;
    row.forEach((c) => {
      const scale = p.same ? (down ? cellW / c.width : rowH / c.height) : 1;
      const w = c.width * scale;
      const h = c.height * scale;
      placed.push({ c, x: down ? gap + (cellW - w) / 2 : x, y: y + (rowH ? (rowH - h) / 2 : 0), w, h });
      x += w + gap;
      used = Math.max(used, h);
    });
    width = Math.max(width, down ? cellW + 2 * gap : x);
    y += used + gap;
  });
  const shrink = Math.min(1, side / Math.max(width, y));
  const out = makeCanvas(width * shrink, y * shrink);
  const ctx = context(out);
  if (p.background !== 'none') {
    ctx.fillStyle = p.background;
    ctx.fillRect(0, 0, out.width, out.height);
  }
  placed.forEach(({ c, x, y: top, w, h }) => ctx.drawImage(c, x * shrink, top * shrink, w * shrink, h * shrink));
  return out;
};

/** One photo per source, cut to the print size with the face in place. */
export const printTiles = (sources, { w, h, frames = [] }) => {
  const px = (mm) => Math.round((mm / 25.4) * 300);
  return Promise.all(sources.map(async (source, i) => {
    const settings = { kind: 'photo', w: px(w), h: px(h), background: 'keep', edge: 50, stripName: '', stripDate: '' };
    return (await renderForm(source, settings, { frame: frames[i] || null })).canvas;
  }));
};

/** Draws the sheet pages as canvases at `dpi`. */
export const renderSheet = (tiles, p, { dpi = 110, onlyPage = -1 } = {}) => {
  const layout = layoutSheet(p);
  const k = dpi / 25.4;
  const pages = layout.pages.map((cells, index) => {
    if (onlyPage >= 0 && index !== onlyPage) return null;
    const out = makeCanvas(layout.pw * k, layout.ph * k);
    const ctx = context(out);
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, out.width, out.height);
    cells.forEach((cell) => {
      ctx.drawImage(tiles[cell.index % tiles.length], cell.x * k, cell.y * k, cell.w * k, cell.h * k);
      if (p.lines) {
        ctx.strokeStyle = '#9ca3af';
        ctx.lineWidth = Math.max(1, 0.15 * k);
        ctx.strokeRect(cell.x * k, cell.y * k, cell.w * k, cell.h * k);
      }
    });
    return out;
  });
  return { layout, pages };
};

/** Tools that change the open picture. Called as renderers[tool](canvas, settings, { preview, full }). */
export const renderers = {
  background: renderBackground,
  crop: renderCrop,
  adjust: renderAdjust,
  resize: renderResize,
  flatten: renderFlatten,
  hide: renderHide,
  watermark: renderWatermark,
  caption: renderCaption,
  place: renderPlace
};
