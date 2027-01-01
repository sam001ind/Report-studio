/**
 * Sizes for forms. Exam rules change, so the named exams carry the date they were checked and the page tells
 * people to compare with the notice. px = width × height, kb = smallest and largest file.
 */
export const FORM_PRESETS = [
  { id: 'photo-small', kind: 'photo', group: 'Common sizes', name: 'Photo 200 × 230 px, 20 to 50 KB', w: 200, h: 230, min: 20, max: 50 },
  { id: 'photo-print', kind: 'photo', group: 'Common sizes', name: 'Passport photo 3.5 × 4.5 cm', w: 413, h: 531, min: 0, max: 100, dpi: 300 },
  { id: 'photo-square', kind: 'photo', group: 'Common sizes', name: 'Square photo 2 × 2 inch', w: 600, h: 600, min: 0, max: 200, dpi: 300 },
  { id: 'sign-small', kind: 'signature', group: 'Common sizes', name: 'Signature 140 × 60 px, 10 to 20 KB', w: 140, h: 60, min: 10, max: 20 },
  { id: 'sign-wide', kind: 'signature', group: 'Common sizes', name: 'Signature 300 × 100 px, up to 50 KB', w: 300, h: 100, min: 0, max: 50 },
  { id: 'upsc-photo', kind: 'photo', group: 'Exams (checked January 2027)', name: 'UPSC photo', w: 500, h: 500, min: 20, max: 300 },
  { id: 'gate-photo', kind: 'photo', group: 'Exams (checked January 2027)', name: 'GATE photo', w: 480, h: 640, min: 50, max: 200 },
  { id: 'gate-sign', kind: 'signature', group: 'Exams (checked January 2027)', name: 'GATE signature', w: 560, h: 160, min: 50, max: 150 },
  { id: 'ssc-sign', kind: 'signature', group: 'Exams (checked January 2027)', name: 'SSC signature 6 × 2 cm', w: 709, h: 236, min: 10, max: 20, dpi: 300 }
];

const KEY = 'image_tools_sizes_v1';

/** Sizes people saved themselves. Only numbers and a name are kept, never a picture. */
export const loadOwnPresets = () => {
  try {
    const list = JSON.parse(localStorage.getItem(KEY) || '[]');
    return Array.isArray(list) ? list.filter((p) => p?.id && p.w > 0 && p.h > 0) : [];
  } catch {
    return [];
  }
};

export const saveOwnPresets = (list) => {
  try {
    localStorage.setItem(KEY, JSON.stringify(list));
    return true;
  } catch {
    return false;
  }
};

export const PAPERS = [
  { id: 'a4', name: 'A4', w: 210, h: 297 },
  { id: '4x6', name: '4 × 6 inch photo paper', w: 101.6, h: 152.4 },
  { id: '5x7', name: '5 × 7 inch photo paper', w: 127, h: 177.8 },
  { id: 'a5', name: 'A5', w: 148, h: 210 }
];

export const PRINT_SIZES = [
  { id: 'passport', name: 'Passport 3.5 × 4.5 cm', w: 35, h: 45 },
  { id: 'stamp', name: 'Stamp 2 × 2.5 cm', w: 20, h: 25 },
  { id: 'square', name: 'Square 2 × 2 inch', w: 50.8, h: 50.8 },
  { id: 'id', name: 'ID card 2.5 × 3 cm', w: 25, h: 30 },
  { id: 'own', name: 'My own size', w: 35, h: 45 }
];

/** Places as many copies as fit, turning the paper if that fits more. All sizes in mm. */
export const layoutSheet = ({ paper, w, h, gap = 3, margin = 6, count = 0 }) => {
  const fit = (pw, ph) => {
    const cols = Math.max(0, Math.floor((pw - 2 * margin + gap) / (w + gap) + 1e-6));
    const rows = Math.max(0, Math.floor((ph - 2 * margin + gap) / (h + gap) + 1e-6));
    return { pw, ph, cols, rows, perPage: cols * rows };
  };
  const upright = fit(paper.w, paper.h);
  const turned = fit(paper.h, paper.w);
  const best = turned.perPage > upright.perPage ? turned : upright;
  if (!best.perPage) return { ...best, pages: [] };
  const total = count || best.perPage;
  const left = (best.pw - best.cols * w - (best.cols - 1) * gap) / 2;
  const pages = [];
  for (let i = 0; i < total; i += 1) {
    const at = i % best.perPage;
    if (!at) pages.push([]);
    pages[pages.length - 1].push({ index: i, x: left + (at % best.cols) * (w + gap), y: margin + Math.floor(at / best.cols) * (h + gap), w, h });
  }
  return { ...best, pages };
};
