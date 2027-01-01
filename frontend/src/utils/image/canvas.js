/** Small canvas helpers. Pictures are never changed in place: every step returns a new canvas. */

// Browsers refuse larger canvases, and some return an empty picture instead of an error
export const MAX_SIDE = 16384;
export const MAX_PIXELS = 120_000_000;
export const tooLarge = (w, h) => w > MAX_SIDE || h > MAX_SIDE || w * h > MAX_PIXELS;

export const clamp = (v, lo, hi) => Math.min(hi, Math.max(lo, v));
export const smoothstep = (v) => v * v * (3 - 2 * v);

export const makeCanvas = (w, h) => {
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(w));
  canvas.height = Math.max(1, Math.round(h));
  return canvas;
};

export const context = (canvas) => {
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';
  return ctx;
};

export const copyCanvas = (source) => {
  const canvas = makeCanvas(source.width, source.height);
  context(canvas).drawImage(source, 0, 0);
  return canvas;
};

export const pixelsOf = (canvas) => context(canvas).getImageData(0, 0, canvas.width, canvas.height);

export const fromPixels = (image) => {
  const canvas = makeCanvas(image.width, image.height);
  context(canvas).putImageData(image, 0, 0);
  return canvas;
};

/** Halves step by step when shrinking a lot, so thin signature lines are not lost. */
export const resizeCanvas = (source, width, height) => {
  let current = source;
  while (current.width / 2 > width && current.height / 2 > height) {
    const half = makeCanvas(current.width / 2, current.height / 2);
    context(half).drawImage(current, 0, 0, half.width, half.height);
    current = half;
  }
  const out = makeCanvas(width, height);
  context(out).drawImage(current, 0, 0, out.width, out.height);
  return out;
};

export const shrinkToFit = (source, side) => {
  const scale = Math.min(1, side / Math.max(source.width, source.height));
  return scale === 1 ? source : resizeCanvas(source, source.width * scale, source.height * scale);
};

export const cropCanvas = (source, x, y, w, h) => {
  const out = makeCanvas(w, h);
  context(out).drawImage(source, -Math.round(x), -Math.round(y));
  return out;
};

export const onColor = (source, color) => {
  const out = makeCanvas(source.width, source.height);
  const ctx = context(out);
  ctx.fillStyle = color;
  ctx.fillRect(0, 0, out.width, out.height);
  ctx.drawImage(source, 0, 0);
  return out;
};

export const hasTransparency = (canvas) => {
  const { data } = pixelsOf(shrinkToFit(canvas, 400));
  for (let i = 3; i < data.length; i += 4) if (data[i] < 250) return true;
  return false;
};

export const loadImage = (src) =>
  new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('The browser could not open this picture.'));
    img.src = src;
  });

/** Drawing the picture again also leaves out its camera details and location. */
export const fileToCanvas = async (file) => {
  const url = URL.createObjectURL(file);
  try {
    const img = await loadImage(url);
    let width = img.naturalWidth || 1000; // an SVG can have no size of its own
    let height = img.naturalHeight || 1000;
    const shrink = Math.min(1, MAX_SIDE / width, MAX_SIDE / height, Math.sqrt(MAX_PIXELS / (width * height)));
    width = Math.round(width * shrink);
    height = Math.round(height * shrink);
    const canvas = makeCanvas(width, height);
    context(canvas).drawImage(img, 0, 0, width, height);
    return canvas;
  } catch {
    throw new Error(
      /\.hei[cf]$/i.test(file.name)
        ? `"${file.name}" is an iPhone HEIC photo, which this browser cannot open. Open the portal in Safari, or save the photo as JPG first.`
        : `"${file.name}" could not be opened. Use a PNG, JPG, WebP or SVG picture.`
    );
  } finally {
    URL.revokeObjectURL(url);
  }
};

/** Box blur of one channel (Float32Array), edge pixels repeated. Time does not depend on the radius. */
export const boxBlur = (input, w, h, radius) => {
  const r = Math.max(1, Math.round(radius));
  const size = 2 * r + 1;
  const mid = new Float32Array(input.length);
  const out = new Float32Array(input.length);
  for (let y = 0; y < h; y += 1) {
    const row = y * w;
    let sum = 0;
    for (let k = -r; k <= r; k += 1) sum += input[row + clamp(k, 0, w - 1)];
    for (let x = 0; x < w; x += 1) {
      mid[row + x] = sum / size;
      sum += input[row + Math.min(w - 1, x + r + 1)] - input[row + Math.max(0, x - r)];
    }
  }
  for (let x = 0; x < w; x += 1) {
    let sum = 0;
    for (let k = -r; k <= r; k += 1) sum += mid[clamp(k, 0, h - 1) * w + x];
    for (let y = 0; y < h; y += 1) {
      out[y * w + x] = sum / size;
      sum += mid[Math.min(h - 1, y + r + 1) * w + x] - mid[Math.max(0, y - r) * w + x];
    }
  }
  return out;
};
