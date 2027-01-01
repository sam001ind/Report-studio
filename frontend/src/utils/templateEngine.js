import { DEFAULT_STUDIO_TEMPLATE, cloneTemplate } from './reportStudioEngine.js';

export const DEFAULT_REPORT_TEMPLATE = cloneTemplate(DEFAULT_STUDIO_TEMPLATE);

export const TEMPLATE_ARCHETYPES = {
  CUSTOM_TABULAR: {
    id: 'CUSTOM_TABULAR',
    name: 'Report Template Studio',
    description: 'Build publication-grade PDF and styled Excel (.xlsx) reports from any spreadsheet with filtering, sorting, grouping, pivot summaries, formulas, and conditional styling.',
    category: 'Custom General Report',
    icon: 'TableProperties',
    defaultConfig: DEFAULT_REPORT_TEMPLATE
  }
};

/**
 * Lightweight column detector retained for compatibility with external tools.
 */
export function autoDetectDatasetColumns(headers = []) {
  const norm = headers.map((h) => String(h || '').toLowerCase().replace(/[^a-z0-9]/g, ''));

  const findBest = (patterns) => {
    for (const pat of patterns) {
      if (typeof pat === 'string') {
        const idx = norm.findIndex((n) => n === pat);
        if (idx !== -1) return headers[idx];
      } else if (typeof pat === 'function') {
        const idx = norm.findIndex(pat);
        if (idx !== -1) return headers[idx];
      }
    }
    return '';
  };

  return {
    seatNo: findBest(['seatnumber', 'seatno', 'registerno', 'registernumber', 'regno', 'candidatecode', 'prn', (n) => n.includes('seat') || n.includes('reg')]),
    name: findBest(['fullname', 'studentname', 'candidatename', (n) => (n.includes('name') || n.includes('candidate')) && !n.includes('father') && !n.includes('venue') && !n.includes('college') && !n.includes('program') && !n.includes('course') && !n.includes('paper') && !n.includes('regional'), 'name']),
    venueCode: findBest(['venuecode', 'examcentercode', 'centercode', 'centrecode', 'collegeorstudycentercode', (n) => (n.includes('venue') || n.includes('center') || n.includes('centre') || n.includes('college')) && n.includes('code') && !n.includes('regional')]),
    venueName: findBest(['venuename', 'examcentername', 'centername', 'centrename', 'collegeorstudycentername', (n) => (n.includes('venue') || n.includes('center') || n.includes('centre') || n.includes('college')) && (n.includes('name') || n.includes('title')) && !n.includes('regional')]),
    courseCode: findBest(['papercode', 'coursecode', 'subjectcode', 'qpcode', (n) => (n.includes('paper') || n.includes('course') || n.includes('subject') || n.includes('qp')) && n.includes('code')]),
    courseTitle: findBest(['papername', 'coursetitle', 'subjectname', 'coursename', 'papertitle', (n) => (n.includes('paper') || n.includes('course') || n.includes('subject')) && (n.includes('name') || n.includes('title')) && !n.includes('code')]),
    programme: findBest(['programmename', 'programfullname', 'programname', 'branch', 'programmecode', (n) => n.includes('program') && n.includes('name') && !n.includes('term') && !n.includes('code')]),
    examDate: findBest(['examdate', 'date', 'examinationdate', (n) => n.includes('date') && !n.includes('birth')]),
    startTime: findBest(['coursestarttime', 'starttime', 'start', (n) => n.includes('start') && n.includes('time')]),
    endTime: findBest(['courseendtime', 'endtime', 'end', (n) => n.includes('end') && n.includes('time')]),
    count: findBest(['studentcount', 'count', 'nc', 'candidatecount', 'candidates', (n) => (n.includes('student') || n.includes('candidate') || n.includes('total')) && n.includes('count')]),
    session: findBest(['eventname', 'programterm', 'termcode', 'examsession', 'session', (n) => n.includes('event') && n.includes('name')])
  };
}

export function suggestArchetype() {
  return 'CUSTOM_TABULAR';
}
