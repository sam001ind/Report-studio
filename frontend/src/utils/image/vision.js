/**
 * Finds people and faces in a picture. The models ship with this app and run inside the browser, so no picture
 * leaves the computer. Downloaded the first time a tool needs them (about 11 MB), not when the page opens.
 *
 * @mediapipe/tasks-vision is pinned to 0.10.35 on purpose: newer versions send usage reports to Google.
 */
import loaderUrl from '@mediapipe/tasks-vision/vision_wasm_internal.js?url';
import binaryUrl from '@mediapipe/tasks-vision/vision_wasm_internal.wasm?url';
import personUrl from '../../assets/models/selfie_segmenter.tflite?url';
import faceUrl from '../../assets/models/blaze_face_short_range.tflite?url';
import { boxBlur, clamp, context, cropCanvas, fromPixels, makeCanvas, onColor, pixelsOf, shrinkToFit, smoothstep } from './canvas.js';

const absolute = (url) => new URL(url, document.baseURI).href;
const loading = {};

const load = (name, create) => {
  loading[name] ||= create().catch((err) => {
    delete loading[name]; // the next try starts again
    throw new Error('The photo helper could not start. Reload the page and try again.', { cause: err });
  });
  return loading[name];
};

const files = { wasmLoaderPath: absolute(loaderUrl), wasmBinaryPath: absolute(binaryUrl) };

const faceFinder = () => load('face', async () => {
  const { FaceDetector } = await import('@mediapipe/tasks-vision');
  return FaceDetector.createFromOptions(files, {
    baseOptions: { modelAssetPath: absolute(faceUrl), delegate: 'CPU' },
    runningMode: 'IMAGE',
    minDetectionConfidence: 0.5
  });
});

const personFinder = () => load('person', async () => {
  const { ImageSegmenter } = await import('@mediapipe/tasks-vision');
  return ImageSegmenter.createFromOptions(files, {
    baseOptions: { modelAssetPath: absolute(personUrl), delegate: 'CPU' },
    runningMode: 'IMAGE',
    outputCategoryMask: false,
    outputConfidenceMasks: true
  });
});

const faceCache = new WeakMap();
const maskCache = new WeakMap();
const closeMaskCache = new WeakMap();

const remembered = (cache, canvas, work) => {
  if (!cache.has(canvas)) {
    const job = work();
    cache.set(canvas, job);
    job.catch(() => cache.delete(canvas));
  }
  return cache.get(canvas);
};

const overlap = (a, b) => {
  const w = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x);
  const h = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
  return w <= 0 || h <= 0 ? 0 : (w * h) / Math.min(a.w * a.h, b.w * b.h);
};

/** Faces as parts of the picture (0 to 1), largest first. Small faces are found by also looking at each quarter. */
export const findFaces = (canvas) => remembered(faceCache, canvas, async () => {
  const finder = await faceFinder();
  const small = onColor(shrinkToFit(canvas, 1600), '#ffffff');
  const look = (sx, sy, sw, sh) => {
    const tile = makeCanvas(sw, sh);
    context(tile).drawImage(small, -sx, -sy);
    return finder.detect(tile).detections.map(({ boundingBox: b }) => ({
      x: (sx + b.originX) / small.width, y: (sy + b.originY) / small.height, w: b.width / small.width, h: b.height / small.height
    }));
  };
  const { width: w, height: h } = small;
  const found = look(0, 0, w, h);
  if (!found.some((f) => f.h > 0.25)) {
    const [tw, th] = [Math.round(w * 0.6), Math.round(h * 0.6)];
    for (const x of [0, w - tw]) for (const y of [0, h - th]) found.push(...look(x, y, tw, th));
  }
  return found
    .sort((a, b) => b.w * b.h - a.w * a.h)
    .filter((f, i, all) => !all.slice(0, i).some((other) => overlap(other, f) > 0.4));
});

/** Snaps a rough mask to the edges in the photo (guided filter), so hair and shoulders are not cut in a blur. */
const sharpenMask = (mask, light, w, h) => {
  const r = Math.max(2, Math.round(Math.max(w, h) / 110));
  const eps = 0.0008;
  const times = (a, b) => a.map((v, i) => v * b[i]);
  const meanI = boxBlur(light, w, h, r);
  const meanP = boxBlur(mask, w, h, r);
  const meanIP = boxBlur(times(light, mask), w, h, r);
  const meanII = boxBlur(times(light, light), w, h, r);
  const a = meanIP.map((v, i) => (v - meanI[i] * meanP[i]) / (meanII[i] - meanI[i] * meanI[i] + eps));
  const b = meanP.map((v, i) => v - a[i] * meanI[i]);
  const meanA = boxBlur(a, w, h, r);
  const meanB = boxBlur(b, w, h, r);
  return light.map((v, i) => clamp(meanA[i] * v + meanB[i], 0, 1));
};

const maskOf = async (canvas) => {
  const finder = await personFinder();
  const small = onColor(shrinkToFit(canvas, 900), '#ffffff');
  const { width: w, height: h } = small;
  const result = finder.segment(small);
  const raw = result.confidenceMasks[0];
  const rough = Float32Array.from(raw.getAsFloat32Array());
  const fits = raw.width === w && raw.height === h;
  result.close();
  if (!fits) throw new Error('The person could not be separated from the background.');
  const { data } = pixelsOf(small);
  const light = new Float32Array(w * h);
  for (let p = 0, i = 0; p < light.length; p += 1, i += 4) light[p] = (data[i] * 0.3 + data[i + 1] * 0.59 + data[i + 2] * 0.11) / 255;
  return { data: sharpenMask(rough, light, w, h), w, h, found: rough.reduce((n, v) => n + (v > 0.5 ? 1 : 0), 0) / rough.length };
};

/** How surely each pixel belongs to a person: one mask of the whole picture, and a closer one around a small face. */
const personMasks = (canvas, closer) => remembered(closer ? closeMaskCache : maskCache, canvas, async () => {
  if (!closer) return { whole: await maskOf(canvas) };
  const { whole } = await personMasks(canvas, false);
  const [face] = await findFaces(canvas).catch(() => []);
  if (!face || (face.h > 0.3 && whole.found > 0.01)) return { whole };
  const size = face.h * canvas.height;
  const x = clamp((face.x + face.w / 2) * canvas.width - size * 2.5, 0, canvas.width);
  const y = clamp(face.y * canvas.height - size * 1.5, 0, canvas.height);
  const area = { x, y, w: Math.min(size * 5, canvas.width - x), h: Math.min(size * 6, canvas.height - y) };
  const near = await maskOf(cropCanvas(canvas, area.x, area.y, area.w, area.h));
  return near.found > 0.02 ? { whole, near, area } : { whole };
});

const alphaOf = (mask, edge) => {
  const middle = 0.25 + (edge / 100) * 0.5;
  const alpha = new ImageData(mask.w, mask.h);
  for (let p = 0; p < mask.data.length; p += 1) {
    alpha.data[p * 4 + 3] = Math.round(smoothstep(clamp((mask.data[p] - middle + 0.18) / 0.36, 0, 1)) * 255);
  }
  return fromPixels(alpha);
};

/**
 * The person on a see-through background. `edge` 0 to 100 moves the cut line in or out.
 * `closer` looks again around the largest face, which helps when the person is small in the picture.
 */
export const cutOutPerson = async (canvas, edge = 50, closer = false) => {
  const { whole, near, area } = await personMasks(canvas, closer);
  if (!near && whole.found < 0.01) throw new Error('No person was found in this picture, so its background cannot be changed.');
  const mask = makeCanvas(canvas.width, canvas.height);
  const mctx = context(mask);
  mctx.drawImage(alphaOf(whole, edge), 0, 0, mask.width, mask.height);
  if (near) {
    mctx.clearRect(area.x, area.y, area.w, area.h);
    mctx.drawImage(alphaOf(near, edge), area.x, area.y, area.w, area.h);
  }
  const out = makeCanvas(canvas.width, canvas.height);
  const ctx = context(out);
  ctx.drawImage(canvas, 0, 0);
  ctx.globalCompositeOperation = 'destination-in';
  ctx.drawImage(mask, 0, 0);
  return out;
};
