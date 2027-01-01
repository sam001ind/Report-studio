/**
 * Exam dates as written in India: the day comes first. JavaScript's own Date reads 05/11/2026 as
 * 11 May, so text dates must never go to it before these patterns have been tried.
 */
const pad = (n) => String(n).padStart(2, '0');
const isReal = ({ y, m, d }) => m >= 1 && m <= 12 && d >= 1 && d <= new Date(y, m, 0).getDate();

/** Day, month and year of a cell: an Excel date number, a Date, or text. Null when it is not a date. */
export const examDateParts = (value) => {
  if (value === null || value === undefined || value === '') return null;
  const text = value instanceof Date ? '' : String(value).replace(/[\u00A0\u200B\uFEFF]/g, ' ').trim();

  if (/^\d{5}(\.\d+)?$/.test(text)) {
    const serial = Math.floor(Number(text));
    if (serial < 20000 || serial > 80000) return null;
    const date = new Date((serial - 25569) * 86400000);
    return { y: date.getUTCFullYear(), m: date.getUTCMonth() + 1, d: date.getUTCDate() };
  }

  const ymd = text.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?!\d)/);
  if (ymd) {
    const parts = { y: +ymd[1], m: +ymd[2], d: +ymd[3] };
    return isReal(parts) ? parts : null;
  }

  const dmy = text.match(/^(\d{1,2})\s*[-/.]\s*(\d{1,2})\s*[-/.]\s*(\d{4}|\d{2})(?![\d/.-])/);
  if (dmy) {
    const y = dmy[3].length === 2 ? 2000 + +dmy[3] : +dmy[3];
    const dayFirst = { y, m: +dmy[2], d: +dmy[1] };
    if (isReal(dayFirst)) return dayFirst;
    const monthFirst = { y, m: +dmy[1], d: +dmy[2] }; // 11/25/2026 can only be 25 November
    return isReal(monthFirst) ? monthFirst : null;
  }

  // "05 Nov 2026", "5-Nov-26", "Tue Nov 10 2026 00:00:00 GMT+0530"
  if (!(value instanceof Date) && !/[a-z]{3}/i.test(text)) return null;
  const parsed = value instanceof Date ? value : new Date(text.replace(/(\d)(st|nd|rd|th)\b/gi, '$1'));
  if (Number.isNaN(parsed.getTime()) || parsed.getFullYear() <= 1900) return null;
  // Spreadsheet dates can be a few seconds short of midnight in Indian time
  const near = new Date(parsed.getTime() + 60000);
  return { y: near.getFullYear(), m: near.getMonth() + 1, d: near.getDate() };
};

/** DD/MM/YYYY, or the text as it was when it is not a date. */
export const formatExamDate = (value) => {
  const p = examDateParts(value);
  return p ? `${pad(p.d)}/${pad(p.m)}/${p.y}` : String(value ?? '').trim();
};

/** YYYY-MM-DD for sorting. Blank and unreadable dates go last. */
export const examDateSortKey = (value) => {
  const p = examDateParts(value);
  return p ? `${p.y}-${pad(p.m)}-${pad(p.d)}` : `9999-${String(value ?? '').trim() || '~'}`;
};

export const compareExamDates = (a, b) => examDateSortKey(a).localeCompare(examDateSortKey(b));
