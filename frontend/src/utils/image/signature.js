/**
 * Lifts a signature off its paper. The paper's own brightness is measured across the picture first, so a phone
 * photo with a shadow on one side comes out as clean as a scan.
 */
import { boxBlur, clamp, smoothstep } from './canvas.js';

export const INK_COLORS = { black: '#111111', blue: '#12309a' };

const hexToRgb = (hex) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16));

/** How bright the paper is around each pixel, from the brightest part of each small block. */
export const paperBrightness = (light, w, h) => {
  const block = Math.max(8, Math.round(Math.max(w, h) / 50));
  const bw = Math.ceil(w / block);
  const bh = Math.ceil(h / block);
  let grid = new Float32Array(bw * bh);
  for (let y = 0; y < h; y += 1) {
    const row = Math.floor(y / block) * bw;
    for (let x = 0; x < w; x += 1) {
      const at = row + Math.floor(x / block);
      if (light[y * w + x] > grid[at]) grid[at] = light[y * w + x];
    }
  }
  // A block filled with ink borrows the brightness of its neighbours
  const wide = new Float32Array(grid.length);
  for (let y = 0; y < bh; y += 1) {
    for (let x = 0; x < bw; x += 1) {
      let best = 0;
      for (let dy = -2; dy <= 2; dy += 1) {
        for (let dx = -2; dx <= 2; dx += 1) {
          best = Math.max(best, grid[clamp(y + dy, 0, bh - 1) * bw + clamp(x + dx, 0, bw - 1)]);
        }
      }
      wide[y * bw + x] = best;
    }
  }
  grid = boxBlur(wide, bw, bh, 2);
  return (x, y) => {
    const gx = clamp(x / block - 0.5, 0, bw - 1);
    const gy = clamp(y / block - 0.5, 0, bh - 1);
    const x0 = Math.floor(gx);
    const y0 = Math.floor(gy);
    const x1 = Math.min(bw - 1, x0 + 1);
    const y1 = Math.min(bh - 1, y0 + 1);
    const fx = gx - x0;
    const fy = gy - y0;
    return (grid[y0 * bw + x0] * (1 - fx) + grid[y0 * bw + x1] * fx) * (1 - fy)
      + (grid[y1 * bw + x0] * (1 - fx) + grid[y1 * bw + x1] * fx) * fy;
  };
};

/** Clears ink spots smaller than `limit` pixels: dust, paper grain, JPEG noise. */
const removeSpecks = (alpha, w, h, limit) => {
  const seen = new Uint8Array(alpha.length);
  const stack = [];
  for (let start = 0; start < alpha.length; start += 1) {
    if (seen[start] || alpha[start] < 0.08) continue;
    const spot = [];
    let size = 0;
    stack.push(start);
    seen[start] = 1;
    while (stack.length) {
      const at = stack.pop();
      size += 1;
      if (size <= limit) spot.push(at);
      const x = at % w;
      for (let dy = -1; dy <= 1; dy += 1) {
        for (let dx = -1; dx <= 1; dx += 1) {
          const next = at + dy * w + dx;
          if (x + dx < 0 || x + dx >= w || next < 0 || next >= alpha.length || seen[next] || alpha[next] < 0.08) continue;
          seen[next] = 1;
          stack.push(next);
        }
      }
    }
    if (size <= limit) spot.forEach((at) => { alpha[at] = 0; });
  }
};

/**
 * `image` is ImageData and is changed in place.
 * tolerance 0–100: how dark a mark must be to count as ink. softness 0–100: how gradual the edge is.
 * ink: 'keep' for the original colour, or a #rrggbb colour. despeckle: remove dust.
 */
export const cleanSignature = (image, { tolerance = 35, softness = 30, ink = 'keep', despeckle = true } = {}) => {
  const { data, width: w, height: h } = image;
  const light = new Float32Array(w * h);
  for (let p = 0, i = 0; p < light.length; p += 1, i += 4) {
    const a = data[i + 3] / 255;
    // Blue and black ink are both darkest in their weakest channel. See-through counts as white paper.
    light[p] = Math.min(data[i], data[i + 1], data[i + 2]) * a + 255 * (1 - a);
  }
  const paper = paperBrightness(light, w, h);
  const from = 0.04 + (tolerance / 100) * 0.55;
  const span = 0.03 + (softness / 100) * 0.4;
  const alpha = new Float32Array(w * h);
  for (let y = 0, p = 0; y < h; y += 1) {
    for (let x = 0; x < w; x += 1, p += 1) {
      const darkness = 1 - light[p] / Math.max(1, paper(x, y));
      alpha[p] = smoothstep(clamp((darkness - from) / span, 0, 1));
    }
  }
  if (despeckle) removeSpecks(alpha, w, h, Math.max(3, Math.round(((Math.max(w, h) / 1000) ** 2) * 14)));
  const rgb = ink === 'keep' ? null : hexToRgb(ink);
  for (let p = 0, i = 0; p < alpha.length; p += 1, i += 4) {
    if (rgb) [data[i], data[i + 1], data[i + 2]] = rgb;
    data[i + 3] = Math.round(alpha[p] * 255);
  }
  return image;
};

/** The part of a see-through picture that has something on it, or null when it is empty. */
export const inkBounds = ({ data, width: w, height: h }, pad = 0) => {
  let [left, top, right, bottom] = [w, h, -1, -1];
  for (let y = 0; y < h; y += 1) {
    for (let x = 0; x < w; x += 1) {
      if (data[(y * w + x) * 4 + 3] < 24) continue;
      if (x < left) left = x;
      if (x > right) right = x;
      if (y < top) top = y;
      bottom = y;
    }
  }
  if (right < 0) return null;
  const x = Math.max(0, left - pad);
  const y = Math.max(0, top - pad);
  return { x, y, w: Math.min(w, right + 1 + pad) - x, h: Math.min(h, bottom + 1 + pad) - y };
};

/** True when most of the picture is plain pale paper, so the signature cleaner is the right tool for it. */
export const looksLikePaper = ({ data }) => {
  let pale = 0;
  let total = 0;
  let dark = 0;
  for (let i = 0; i < data.length; i += 4) {
    total += 1;
    const hi = Math.max(data[i], data[i + 1], data[i + 2]);
    const lo = Math.min(data[i], data[i + 1], data[i + 2]);
    if (data[i + 3] < 30 || (lo > 125 && hi - lo < 60)) pale += 1;
    else if (lo < 90) dark += 1;
  }
  return pale / total > 0.8 && dark / total < 0.16;
};
