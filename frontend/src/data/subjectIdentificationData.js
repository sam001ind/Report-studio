import { KANNUR_SUBJECT_NAMES } from '../utils/adesSimulationHelpers.js';

export const SUBJECT_IDENTIFICATION_STORAGE_KEY = 'opsgrid_subject_identification_v1';
export const SUBJECT_IDENTIFICATION_UPDATED_EVENT = 'opsgrid:subjects-updated';

export const SUBJECT_IDENTIFICATION_HEADERS = [
  'Subject Code',
  'Subject Name',
  'Faculty / Stream'
];

export const DEFAULT_SUBJECT_IDENTIFICATIONS = Object.entries(KANNUR_SUBJECT_NAMES)
  .map(([code, name]) => ({
    code: String(code || '').trim().toUpperCase(),
    name: String(name || '').trim(),
    faculty: ''
  }))
  .filter((item) => item.code && item.name)
  .sort((a, b) => a.code.localeCompare(b.code));

export const normalizeSubjectCode = (code = '') =>
  String(code || '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, '');

export const normalizeSubjectRecord = (item = {}) => ({
  code: normalizeSubjectCode(item.code ?? item['Subject Code'] ?? item.subjectCode ?? ''),
  name: String(item.name ?? item['Subject Name'] ?? item.subjectName ?? '').trim(),
  faculty: String(item.faculty ?? item['Faculty / Stream'] ?? item.stream ?? '').trim()
});

export const dedupeSubjectIdentifications = (records = []) => {
  const map = new Map();
  let duplicatesSkipped = 0;

  for (let i = 0; i < records.length; i++) {
    const rec = normalizeSubjectRecord(records[i]);
    if (!rec.code || !rec.name) continue;
    if (map.has(rec.code)) {
      duplicatesSkipped += 1;
      // Preserve faculty if incoming adds it to an existing code with blank faculty
      const prev = map.get(rec.code);
      if (!prev.faculty && rec.faculty) {
        map.set(rec.code, { ...prev, faculty: rec.faculty });
      }
      continue;
    }
    map.set(rec.code, rec);
  }

  return {
    records: Array.from(map.values()).sort((a, b) => a.code.localeCompare(b.code)),
    duplicatesSkipped
  };
};

export const mergeSubjectIdentifications = (existing = [], incoming = []) => {
  const map = new Map();
  for (let i = 0; i < existing.length; i++) {
    const rec = normalizeSubjectRecord(existing[i]);
    if (rec.code && rec.name) map.set(rec.code, rec);
  }

  let added = 0;
  let updated = 0;
  let unchanged = 0;

  for (let i = 0; i < incoming.length; i++) {
    const rec = normalizeSubjectRecord(incoming[i]);
    if (!rec.code || !rec.name) continue;
    const prev = map.get(rec.code);
    if (!prev) {
      map.set(rec.code, rec);
      added += 1;
    } else if (prev.name !== rec.name || (rec.faculty && prev.faculty !== rec.faculty)) {
      map.set(rec.code, {
        code: rec.code,
        name: rec.name,
        faculty: rec.faculty || prev.faculty
      });
      updated += 1;
    } else {
      unchanged += 1;
    }
  }

  return {
    records: Array.from(map.values()).sort((a, b) => a.code.localeCompare(b.code)),
    added,
    updated,
    unchanged
  };
};

export const findDuplicateSubjectCode = (records = [], code = '', ignoreCode = '') => {
  const norm = normalizeSubjectCode(code);
  const ignore = normalizeSubjectCode(ignoreCode);
  if (!norm) return null;
  return records.find((r) => {
    const rc = normalizeSubjectCode(r.code);
    return rc === norm && rc !== ignore;
  }) || null;
};

let memoryCachedMap = null;

export const buildSubjectCodeMap = (records = []) => {
  const map = { ...KANNUR_SUBJECT_NAMES };
  const list = Array.isArray(records) ? records : [];
  for (let i = 0; i < list.length; i++) {
    const rec = normalizeSubjectRecord(list[i]);
    if (rec.code && rec.name) {
      map[rec.code] = rec.name;
    }
  }
  return map;
};

export const loadSubjectIdentifications = () => {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      const raw = window.localStorage.getItem(SUBJECT_IDENTIFICATION_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed) && parsed.length > 0) {
          const { records } = dedupeSubjectIdentifications(parsed);
          memoryCachedMap = buildSubjectCodeMap(records);
          return records;
        }
      }
    }
  } catch {
    // Fallback to defaults below
  }

  const defaults = DEFAULT_SUBJECT_IDENTIFICATIONS.map((r) => ({ ...r }));
  memoryCachedMap = buildSubjectCodeMap(defaults);
  return defaults;
};

export const getActiveSubjectCodeMap = () => {
  if (memoryCachedMap) return memoryCachedMap;
  loadSubjectIdentifications();
  return memoryCachedMap || { ...KANNUR_SUBJECT_NAMES };
};

export const saveSubjectIdentifications = (records = []) => {
  const { records: clean } = dedupeSubjectIdentifications(records);
  memoryCachedMap = buildSubjectCodeMap(clean);

  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(SUBJECT_IDENTIFICATION_STORAGE_KEY, JSON.stringify(clean));
    }
    if (typeof window !== 'undefined' && typeof window.dispatchEvent === 'function') {
      window.dispatchEvent(new CustomEvent(SUBJECT_IDENTIFICATION_UPDATED_EVENT, { detail: { count: clean.length } }));
    }
  } catch {
    // Ignore storage quota errors
  }

  return clean;
};

export const resetSubjectIdentifications = () => {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.removeItem(SUBJECT_IDENTIFICATION_STORAGE_KEY);
    }
  } catch {
    // Ignore
  }
  return saveSubjectIdentifications(DEFAULT_SUBJECT_IDENTIFICATIONS);
};

export const parseSubjectIdentificationsFromAoA = (aoa = []) => {
  if (!Array.isArray(aoa) || aoa.length === 0) return [];

  const normHdr = (v) => String(v ?? '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
  const codeAliases = new Set(['subjectcode', 'code', 'subcode', 'stem', 'coursecodeprefix', 'disciplinecode']);
  const nameAliases = new Set(['subjectname', 'subject', 'name', 'disciplinename', 'discipline', 'department', 'departmentname']);
  const facAliases = new Set(['facultystream', 'faculty', 'stream', 'category', 'notes', 'remarks']);

  let headerIdx = -1;
  let codeCol = -1;
  let nameCol = -1;
  let facCol = -1;

  for (let r = 0; r < Math.min(aoa.length, 15); r++) {
    const row = Array.isArray(aoa[r]) ? aoa[r] : [];
    let cIdx = -1;
    let nIdx = -1;
    let fIdx = -1;
    for (let c = 0; c < row.length; c++) {
      const h = normHdr(row[c]);
      if (!h) continue;
      if (cIdx === -1 && codeAliases.has(h)) cIdx = c;
      else if (nIdx === -1 && nameAliases.has(h)) nIdx = c;
      else if (fIdx === -1 && facAliases.has(h)) fIdx = c;
    }
    if (cIdx !== -1 && nIdx !== -1) {
      headerIdx = r;
      codeCol = cIdx;
      nameCol = nIdx;
      facCol = fIdx;
      break;
    }
  }

  if (headerIdx === -1) {
    // Fallback: assume col 0 = code, col 1 = name, col 2 = faculty
    headerIdx = 0;
    codeCol = 0;
    nameCol = 1;
    facCol = 2;
  }

  const parsed = [];
  for (let r = headerIdx + 1; r < aoa.length; r++) {
    const row = Array.isArray(aoa[r]) ? aoa[r] : [];
    const code = normalizeSubjectCode(row[codeCol]);
    const name = String(row[nameCol] ?? '').trim();
    const faculty = facCol !== -1 ? String(row[facCol] ?? '').trim() : '';
    if (!code || !name) continue;
    // Skip accidental header repeat
    if (code === 'SUBJECTCODE' || name.toLowerCase() === 'subject name') continue;
    parsed.push({ code, name, faculty });
  }

  return parsed;
};

export const SUBJECT_IDENTIFICATION_TEMPLATE_SPEC = {
  filename: 'Subject_Identification_Master_Template.xlsx',
  title: 'Subject Identification Master — Import Template',
  overview:
    'Map 2–6 letter FYUGP course-code subject stems (e.g., BOT in KU1DSCBOT101) to their official Subject Names for Major/Minor detection in the Student Course Selection & Mark Aggregator.',
  sheets: [
    {
      name: 'Subject_Identification',
      columns: [
        {
          header: 'Subject Code',
          required: 'Required',
          format: 'Text (2–6 uppercase letters)',
          width: 18,
          asText: true,
          description: '2–6 letter uppercase subject stem extracted from DSC/DSE course codes (e.g. BOT from KU1DSCBOT101, AAM from KU5DSCAAM301).'
        },
        {
          header: 'Subject Name',
          required: 'Required',
          format: 'Text',
          width: 38,
          description: 'Full official subject name displayed in Major/Minor badges, filters, and Excel audits.'
        },
        {
          header: 'Faculty / Stream',
          required: 'Optional',
          format: 'Text',
          width: 22,
          description: 'Optional faculty or stream grouping (e.g. Science, Commerce, Arts, Management).'
        }
      ],
      sampleRows: [
        { 'Subject Code': 'BOT', 'Subject Name': 'Botany', 'Faculty / Stream': 'Science' },
        { 'Subject Code': 'AAM', 'Subject Name': 'Aviation and Airport Management', 'Faculty / Stream': 'Management' },
        { 'Subject Code': 'CHE', 'Subject Name': 'Chemistry', 'Faculty / Stream': 'Science' }
      ]
    }
  ]
};
