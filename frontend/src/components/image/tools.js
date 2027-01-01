import { Code2, Combine, Crop, EyeOff, FileCheck2, FileDown, Maximize2, MessageSquareText, PenLine, Printer, ScanLine, Scissors, Stamp, SunMedium, Type } from 'lucide-react';

export const TOOL_GROUPS = [
  {
    name: 'For forms',
    tools: [
      { id: 'form', name: 'Form photo or signature', short: 'Form size', icon: FileCheck2, hint: 'Exact pixels and KB, face in place, plain background. Works on many pictures at once.' },
      { id: 'sign', name: 'Signature studio', short: 'Signature', icon: PenLine, hint: 'Draw, type or photograph a signature.' },
      { id: 'sheet', name: 'Print sheet', short: 'Print', icon: Printer, hint: 'Passport photos laid out on paper, ready to print and cut.' }
    ]
  },
  {
    name: 'Edit',
    tools: [
      { id: 'background', name: 'Remove background', short: 'Background', icon: Scissors, hint: 'Cut out a person, lift ink off paper, or clear one colour.' },
      { id: 'crop', name: 'Crop, rotate, straighten', short: 'Crop', icon: Crop, hint: 'Drag on the picture to choose what to keep.' },
      { id: 'adjust', name: 'Light and colour', short: 'Light', icon: SunMedium, hint: 'Fix dark photos, or turn a page into a clean black and white scan.' },
      { id: 'resize', name: 'Resize or enlarge', short: 'Resize', icon: Maximize2, hint: 'Set the width and height. Enlarging cannot add new detail.' },
      { id: 'flatten', name: 'Flatten a page photo', short: 'Flatten', icon: ScanLine, hint: 'Put the dots on the corners of a page or card to make it straight.' }
    ]
  },
  {
    name: 'Add or hide',
    tools: [
      { id: 'hide', name: 'Hide private details', short: 'Hide', icon: EyeOff, hint: 'Drag over numbers, signatures or faces. You can hide several places.' },
      { id: 'place', name: 'Add signature or logo', short: 'Add logo', icon: Stamp, hint: 'Put another picture on top, then drag it into place.' },
      { id: 'watermark', name: 'Watermark', short: 'Watermark', icon: Type, hint: 'Drag the words to where you want them.' },
      { id: 'caption', name: 'Caption', short: 'Caption', icon: MessageSquareText, hint: 'Bold words across the top and bottom, as in a meme.' }
    ]
  },
  {
    name: 'Save and make',
    tools: [
      { id: 'save', name: 'File size and format', short: 'File size', icon: FileDown, hint: 'Get under a KB limit, or change to JPG, PNG or WebP.' },
      { id: 'combine', name: 'Join pictures', short: 'Join', icon: Combine, hint: 'Put all open pictures into one, such as a photo above a signature.' },
      { id: 'html', name: 'HTML to picture', short: 'HTML', icon: Code2, hint: 'Draw pasted HTML code as a picture.' }
    ]
  }
];

export const TOOLS = Object.fromEntries(TOOL_GROUPS.flatMap((g) => g.tools).map((t) => [t.id, t]));

export const WHOLE_CROP = { turns: 0, flipH: false, flipV: false, angle: 0, box: null };
export const PAGE_CORNERS = [[0.06, 0.06], [0.94, 0.06], [0.94, 0.94], [0.06, 0.94]];

export const DEFAULTS = {
  sign: {},
  form: { preset: 'photo-small', kind: 'photo', w: 200, h: 230, min: 20, max: 50, dpi: 0, background: 'keep', edge: 50, stripName: '', stripDate: '', nameFromFile: false, clean: true, ink: 'keep', tolerance: 35 },
  sheet: { paper: 'a4', size: 'passport', w: 35, h: 45, gap: 3, margin: 6, count: 8, fill: false, lines: true, all: false },
  background: { mode: 'auto', edge: 50, tolerance: 35, softness: 30, ink: 'keep', despeckle: true, trim: true, picked: null, fill: 'none', strokes: [], brush: 'off', brushSize: 4 },
  crop: { ...WHOLE_CROP, ratio: 'free' },
  adjust: { auto: false, brightness: 0, contrast: 0, saturation: 0, warmth: 0, shadows: 0, sharpen: 0, soften: 0, look: 'none' },
  resize: { mode: 'px', w: '', h: '', last: 'w', lock: true, percent: 50, crisp: true },
  flatten: { corners: PAGE_CORNERS, shape: 'auto' },
  hide: { areas: [], style: 'black', strength: 60 },
  place: { image: null, name: '', box: null, opacity: 100, angle: 0, dropPaper: true },
  watermark: { text: 'CONFIDENTIAL', color: '#dc2626', size: 8, opacity: 35, x: 0.5, y: 0.5, angle: -30, tile: false },
  caption: { top: '', bottom: '', size: 9, capitals: true },
  save: { type: 'image/jpeg', way: 'kb', maxKB: 100, quality: 85, background: '#ffffff', mayShrink: true },
  combine: { direction: 'down', columns: 2, gap: 3, same: true, background: '#ffffff' },
  html: { code: '<div style="width:600px;height:350px;background:#176b87;color:#fff;display:flex;align-items:center;justify-content:center;font-family:sans-serif;border-radius:12px;"><h2>OpsGrid Workbench Image</h2></div>', w: 600, h: 350 }
};

/** Settings that belong to one picture. They start fresh for the next one; the rest is kept. */
export const PER_PICTURE = {
  background: { picked: null, strokes: [], brush: 'off' },
  crop: WHOLE_CROP,
  flatten: { corners: PAGE_CORNERS },
  hide: { areas: [] },
  place: { box: null },
  resize: { w: '', h: '' }
};

/** Tools whose effect shows as soon as they open, before any setting is touched. */
export const SHOWS_AT_ONCE = ['background', 'watermark', 'place'];
/** Tools that can do the same to every open picture. */
export const FOR_ALL = ['background', 'crop', 'adjust', 'resize', 'watermark', 'caption', 'save', 'form'];
