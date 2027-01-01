/**
 * Drag-and-drop for every upload box in the portal.
 *
 * Most upload boxes are a label around a hidden file input. Dropping a file on
 * one of those made the browser leave the page to open the file, losing the
 * work in progress. This catches any drop a page does not handle itself and
 * hands the files to the nearest upload box, through the same change event the
 * file picker fires, so each tool reads the file exactly as it does today.
 *
 * Add data-no-drop to an input that should only ever be used through its button.
 */
import { toast } from '../components/ui/feedback';

const ACTIVE_CLASS = 'og-drop-active';
const INPUT_SELECTOR = 'input[type="file"]:not([disabled]):not([data-no-drop])';

let installed = false;
let highlighted = null;

const carriesFiles = (e) => Array.from(e.dataTransfer?.types || []).includes('Files');

const isFileInput = (el) => el?.tagName === 'INPUT' && el.type === 'file' && !el.disabled;

const highlight = (el) => {
  if (highlighted === el) return;
  highlighted?.classList.remove(ACTIVE_CLASS);
  highlighted = el;
  highlighted?.classList.add(ACTIVE_CLASS);
};

/** The closest ancestor that holds an upload input. Ambiguous when it holds several. */
const findDropZone = (target) => {
  let el = target instanceof Element ? target : target?.parentElement;
  while (el && el.id !== 'root' && el !== document.body) {
    const inputs = el.querySelectorAll(INPUT_SELECTOR);
    if (inputs.length === 1) return { input: inputs[0], zone: el };
    if (inputs.length > 1) return { ambiguous: true };
    // Never reach past a dialog into the page behind it
    if (window.getComputedStyle(el).position === 'fixed') return {};
    el = el.parentElement;
  }
  return {};
};

export const fileMatchesAccept = (file, accept) => {
  const rules = String(accept || '')
    .split(',')
    .map((r) => r.trim().toLowerCase())
    .filter(Boolean);
  if (!rules.length) return true;
  const name = String(file.name || '').toLowerCase();
  const type = String(file.type || '').toLowerCase();
  return rules.some((rule) => {
    if (rule.startsWith('.')) return name.endsWith(rule);
    if (rule.endsWith('/*')) return type.startsWith(rule.slice(0, -1));
    return type === rule;
  });
};

const onDragOver = (e) => {
  if (!carriesFiles(e)) return;
  if (e.defaultPrevented || isFileInput(e.target)) {
    highlight(null);
    return;
  }
  e.preventDefault();
  const { input, zone } = findDropZone(e.target);
  e.dataTransfer.dropEffect = input ? 'copy' : 'none';
  highlight(zone || null);
};

const onDrop = (e) => {
  highlight(null);
  if (!carriesFiles(e) || e.defaultPrevented || isFileInput(e.target)) return;
  e.preventDefault();
  const files = Array.from(e.dataTransfer.files || []);
  if (!files.length) return;
  const { input, ambiguous } = findDropZone(e.target);
  if (!input) {
    if (ambiguous) toast.warning('This page has more than one upload box. Drop the file on the one you want.');
    return;
  }
  const rejected = files.filter((f) => !fileMatchesAccept(f, input.accept));
  if (rejected.length) {
    toast.error(`This box takes ${input.accept.replace(/\s*,\s*/g, ', ')} files. Not added: ${rejected.map((f) => f.name).join(', ')}`);
    return;
  }
  if (files.length > 1 && !input.multiple) {
    toast.warning('This box takes one file at a time. Drop a single file.');
    return;
  }
  input.files = e.dataTransfer.files;
  input.dispatchEvent(new Event('change', { bubbles: true }));
};

export const installFileDrop = () => {
  if (installed || typeof window === 'undefined') return;
  installed = true;
  // Browsers stay silent when the same file is chosen twice. Empty the box as the picker opens,
  // so a corrected file with the same name is read again.
  window.addEventListener('click', (e) => { if (isFileInput(e.target)) e.target.value = ''; }, true);
  window.addEventListener('dragover', onDragOver);
  window.addEventListener('drop', onDrop);
  window.addEventListener('dragleave', (e) => {
    if (!e.relatedTarget) highlight(null);
  });
  window.addEventListener('dragend', () => highlight(null));
};
