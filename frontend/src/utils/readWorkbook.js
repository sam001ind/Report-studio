import * as XLSX from 'xlsx';

/**
 * Opens a spreadsheet, and keeps text files (CSV, TSV and the HTML tables that ERP systems save as
 * .xls) exactly as they were written.
 *
 * SheetJS guesses types in text files as if they came from the United States: 05/11/2026 becomes
 * 11 May, a 16-digit PRN loses its last digits, 00123 becomes 123, and Malayalam in a CSV turns into
 * odd letters. Here only plain numbers of up to 15 digits become numbers; everything else stays text.
 * Real Excel files are not changed.
 */

const PLAIN_NUMBER = /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/;
const GROUPED_NUMBER = /^-?\d{1,3}(?:,\d{2,3})*,\d{3}(?:\.\d+)?$/;
const MARKUP = /^\s*(?:<!doctype html|<html|<table|<head|<body|<meta|<style|<div)/i;

const toBytes = (data) => {
  if (data instanceof Uint8Array) return data;
  if (ArrayBuffer.isView(data)) return new Uint8Array(data.buffer, data.byteOffset, data.byteLength);
  return new Uint8Array(data);
};

/** The text of a CSV, TSV or HTML file, or null when the bytes are a real workbook. */
const readAsText = (bytes) => {
  if (bytes.length < 2) return null;
  const starts = (...codes) => codes.every((c, i) => bytes[i] === c);
  if (starts(0xff, 0xfe)) return new TextDecoder('utf-16le').decode(bytes);
  if (starts(0xfe, 0xff)) return new TextDecoder('utf-16be').decode(bytes);
  if (starts(0x50, 0x4b) || starts(0xd0, 0xcf) || starts(0x09, 0x08) || starts(0x25, 0x50, 0x44, 0x46)) return null;
  if (bytes.subarray(0, 4096).includes(0)) return null;
  const head = new TextDecoder('windows-1252').decode(bytes.subarray(0, 4096)).replace(/^ï»¿/, '');
  // Excel XML, SYLK, DIF and RTF carry their own types, so SheetJS reads those
  if (/^\s*<\?xml/i.test(head) && !/<html|<table/i.test(head)) return null;
  if (/^(?:ID;|TABLE\r?\n0,1|\{\\rtf)/.test(head)) return null;
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
};

const restoreNumbers = (sheet) => {
  const fix = (cell) => {
    if (!cell || cell.t !== 's' || typeof cell.v !== 'string') return;
    const text = cell.v.trim();
    const bare = GROUPED_NUMBER.test(text) ? text.replace(/,/g, '') : text;
    if (!PLAIN_NUMBER.test(bare) || bare.replace(/[-.]/g, '').length > 15) return;
    cell.t = 'n';
    cell.v = Number(bare);
    cell.w = text;
  };
  const rows = Array.isArray(sheet) ? sheet : sheet['!data'];
  if (rows) rows.forEach((row) => row?.forEach(fix));
  else Object.keys(sheet).forEach((ref) => ref[0] !== '!' && fix(sheet[ref]));
};

const unwrapQuotedFormulas = (text) => text.replace(/(^|[,;\t\n])"?="{1,2}([^"\r\n]*)"{1,2}"?(?=[,;\t\r\n]|$)/g, '$1"$2"');

/** The help sheet inside this app's own templates is not data. */
export const isGuideSheet = (name) => /^\s*instructions[_ ]guide\s*$/i.test(String(name ?? ''));

const withoutGuide = (workbook) => {
  const names = workbook.SheetNames || [];
  const keep = names.filter((name) => !isGuideSheet(name));
  if (keep.length > 0 && keep.length < names.length) {
    names.filter(isGuideSheet).forEach((name) => delete workbook.Sheets[name]);
    workbook.SheetNames = keep;
  }
  return workbook;
};

/**
 * Takes the same options as XLSX.read for `type: 'array'`. With `raw: true` numbers in text files stay text too.
 * @param {ArrayBuffer | Uint8Array} data
 * @param {import('xlsx').ParsingOptions} [options]
 */
export const readWorkbook = (data, options = {}) => {
  const bytes = toBytes(data);
  const text = readAsText(bytes);
  if (text === null) return withoutGuide(XLSX.read(bytes, { ...options, type: 'array' }));
  // Exports write ="00123" to protect a code from Excel; take the code out of it
  const clean = MARKUP.test(text) || !text.includes('="') ? text : unwrapQuotedFormulas(text);
  const workbook = XLSX.read(clean, { ...options, type: 'string', raw: true, cellDates: false });
  if (options.raw !== true) Object.values(workbook.Sheets).forEach(restoreNumbers);
  return workbook;
};
