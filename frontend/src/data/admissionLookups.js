import * as XLSX from 'xlsx';
import {
  getEncryptedStorageItem,
  setEncryptedStorageItem,
  isSessionVaultUnlocked
} from '../utils/securityCrypto.js';

// Official Kannur University Lookups & Standard Target Schema
// Sourced from kreap26vfyfyimp2026updated_working file.xlsx (Kannur IDs sheet)

export const KANNUR_CATEGORIES = {
  "SEBC-Other Backward Hindu": "10",
  "SEBC-Muslim": "10",
  "SEBC-Ezhava/Thiyya/Billava": "10",
  "Scheduled Castes": "2",
  "General": "1",
  "EWS": "1",
  "Scheduled Tribes": "3",
  "SEBC-Latin Catholic(LC)": "10"
};

export const CATEGORY_LOOKUP = {
  "sebcotherbackwardhindu": {"id":"10","name":"SEBC-Other Backward Hindu"},
  "sebc-other backward hindu": {"id":"10","name":"SEBC-Other Backward Hindu"},
  "sebcmuslim": {"id":"10","name":"SEBC-Muslim"},
  "sebc-muslim": {"id":"10","name":"SEBC-Muslim"},
  "sebcezhavathiyyabillava": {"id":"10","name":"SEBC-Ezhava/Thiyya/Billava"},
  "sebc-ezhava/thiyya/billava": {"id":"10","name":"SEBC-Ezhava/Thiyya/Billava"},
  "scheduledcastes": {"id":"2","name":"Scheduled Castes"},
  "scheduled castes": {"id":"2","name":"Scheduled Castes"},
  "general": {"id":"1","name":"General"},
  "ews": {"id":"1","name":"EWS"},
  "scheduledtribes": {"id":"3","name":"Scheduled Tribes"},
  "scheduled tribes": {"id":"3","name":"Scheduled Tribes"},
  "sebclatincatholiclc": {"id":"10","name":"SEBC-Latin Catholic(LC)"},
  "sebc-latin catholic(lc)": {"id":"10","name":"SEBC-Latin Catholic(LC)"},
  "gen": {"id":"1","name":"General"},
  "open": {"id":"1","name":"General"},
  "sc": {"id":"2","name":"Scheduled Castes"},
  "scheduled caste": {"id":"2","name":"Scheduled Castes"},
  "st": {"id":"3","name":"Scheduled Tribes"},
  "scheduled tribe": {"id":"3","name":"Scheduled Tribes"},
  "sebc": {"id":"10","name":"SEBC"},
  "obc": {"id":"10","name":"SEBC"},
  "general/oec": {"id":"10","name":"General/OEC"},
  "generaloec": {"id":"10","name":"General/OEC"},
  "oec": {"id":"10","name":"General/OEC"},
  "sebc-obh": {"id":"10","name":"SEBC-Other Backward Hindu"},
  "sebcobh": {"id":"10","name":"SEBC-Other Backward Hindu"},
  "sebc-other backward christian": {"id":"10","name":"SEBC-Other Backward Christian"},
  "sebcotherbackwardchristian": {"id":"10","name":"SEBC-Other Backward Christian"},
  "muslim": {"id":"10","name":"SEBC-Muslim"},
  "thiyya": {"id":"10","name":"SEBC-Ezhava/Thiyya/Billava"},
  "thiyyas": {"id":"10","name":"SEBC-Ezhava/Thiyya/Billava"},
  "ezhava": {"id":"10","name":"SEBC-Ezhava/Thiyya/Billava"},
  "latin": {"id":"10","name":"SEBC-Latin Catholic(LC)"},
  "latin catholic": {"id":"10","name":"SEBC-Latin Catholic(LC)"}
};

export const KANNUR_RELIGIONS = {
  "Hindu": "1",
  "Islam": "2",
  "Christian": "3",
  "Others": "5"
};

export const RELIGION_LOOKUP = {
  "hindu": {"id":"1","name":"Hindu"},
  "islam": {"id":"2","name":"Islam"},
  "christian": {"id":"3","name":"Christian"},
  "others": {"id":"5","name":"Others"},
  "muslim": {"id":"2","name":"Islam"}
};

export const CASTE_LOOKUP = {
  "adidravida": "178",
  "adi dravida": "178",
  "Adi Dravida": "178",
  "adikarnataka": "223",
  "adi karnataka": "223",
  "Adi Karnataka": "223",
  "adiyan": "328",
  "Adiyan": "328",
  "agasa": "2",
  "Agasa": "2",
  "andhurunair": "183",
  "andhuru nair": "183",
  "Andhuru Nair": "183",
  "arayan": "6",
  "Arayan": "6",
  "arunthathiyar": "225",
  "Arunthathiyar": "225",
  "arya": "10",
  "Arya": "10",
  "asari": "11",
  "Asari": "11",
  "baira": "227",
  "Baira": "227",
  "bakuda": "228",
  "Bakuda": "228",
  "bestha": "15",
  "Bestha": "15",
  "bhandariorbhondari": "16",
  "bhandari or bhondari": "16",
  "Bhandari or Bhondari": "16",
  "bharatharotherthanparathar": "230",
  "bharathar(other than parathar)": "230",
  "Bharathar(Other than Parathar)": "230",
  "billava": "312",
  "Billava": "312",
  "bovies": "17",
  "Bovies": "17",
  "chakkiliyan": "231",
  "Chakkiliyan": "231",
  "chaliya": "22",
  "Chaliya": "22",
  "cheramar": "238",
  "Cheramar": "238",
  "cheruman": "239",
  "Cheruman": "239",
  "chettychetties": "313",
  "chetty/chetties": "313",
  "Chetty/Chetties": "313",
  "convertsfromscheduledcastestochristianity": "314",
  "converts from scheduled castes to christianity": "314",
  "Converts from Scheduled Castes to Christianity": "314",
  "devadiga": "26",
  "Devadiga": "26",
  "devanga": "27",
  "Devanga": "27",
  "dheevara": "28",
  "Dheevara": "28",
  "eruman": "31",
  "Eruman": "31",
  "ezhavas": "316",
  "Ezhavas": "316",
  "ezhuthachan": "33",
  "Ezhuthachan": "33",
  "ganaka": "35",
  "Ganaka": "35",
  "gatti": "38",
  "Gatti": "38",
  "general": "393",
  "General": "393",
  "gowda": "40",
  "Gowda": "40",
  "hegde": "42",
  "Hegde": "42",
  "hindunadar": "43",
  "hindu nadar": "43",
  "Hindu Nadar": "43",
  "irivavan": "192",
  "Irivavan": "192",
  "irular": "334",
  "Irular": "334",
  "islam": "323",
  "Islam": "323",
  "jogi": "50",
  "Jogi": "50",
  "kadarwayanadkadar": "336",
  "kadar (wayanad kadar)": "336",
  "Kadar (Wayanad Kadar)": "336",
  "kalarikuruporkalaripanicker": "439",
  "kalarikurup or kalari panicker": "439",
  "Kalarikurup or Kalari Panicker": "439",
  "kalladi": "247",
  "Kalladi": "247",
  "kammalas": "59",
  "Kammalas": "59",
  "kanakkan": "248",
  "Kanakkan": "248",
  "kanisan": "63",
  "Kanisan": "63",
  "kaniyan": "65",
  "Kaniyan": "65",
  "kannian": "69",
  "Kannian": "69",
  "karimpalan": "339",
  "Karimpalan": "339",
  "karuvan": "72",
  "Karuvan": "72",
  "kattunayakan": "340",
  "Kattunayakan": "340",
  "kavara": "249",
  "Kavara": "249",
  "kavuthiyan": "74",
  "Kavuthiyan": "74",
  "kitaran": "79",
  "Kitaran": "79",
  "kollan": "81",
  "Kollan": "81",
  "koraga": "343",
  "Koraga": "343",
  "koteyar": "320",
  "Koteyar": "320",
  "kottarchetties": "321",
  "kottar chetties": "321",
  "Kottar Chetties": "321",
  "kudiya": "344",
  "Kudiya": "344",
  "kudumbi": "85",
  "Kudumbi": "85",
  "kulala": "86",
  "Kulala": "86",
  "kulalan": "196",
  "Kulalan": "196",
  "kurava": "254",
  "Kurava": "254",
  "kuravan": "255",
  "Kuravan": "255",
  "kurichchankurichiyan": "347",
  "kurichchan (kurichiyan)": "347",
  "Kurichchan (Kurichiyan)": "347",
  "kuruman": "348",
  "Kuruman": "348",
  "kurumans": "349",
  "Kurumans": "349",
  "kusavan": "90",
  "Kusavan": "90",
  "latincatholics": "322",
  "latin catholics": "322",
  "Latin Catholics": "322",
  "maila": "257",
  "Maila": "257",
  "malavettuvan": "358",
  "mala vettuvan": "358",
  "Mala Vettuvan": "358",
  "malayan": "205",
  "Malayan": "205",
  "malayarayar": "365",
  "Malayarayar": "365",
  "maniyani": "95",
  "Maniyani": "95",
  "mannan": "259",
  "Mannan": "259",
  "mappila": "168",
  "Mappila": "323",
  "maratisofhosdurgtaluk": "96",
  "maratis of hosdurgtaluk": "96",
  "Maratis of HosdurgTaluk": "96",
  "maratisofkasaragodandhosdurgtaluk": "367",
  "maratis of kasaragod and hosdurg taluk": "367",
  "Maratis of Kasaragod and hosdurg Taluk": "367",
  "maravanmaravar": "97",
  "maravan (maravar)": "97",
  "Maravan (Maravar)": "97",
  "maruthuvar": "98",
  "Maruthuvar": "98",
  "mavilan": "368",
  "Mavilan": "368",
  "melakudi": "369",
  "Melakudi": "369",
  "mogerotherthanmogeyar": "261",
  "moger (other than mogeyar)": "261",
  "Moger (Other than Mogeyar)": "261",
  "mokaya": "208",
  "Mokaya": "208",
  "moosari": "108",
  "Moosari": "108",
  "mukaya": "109",
  "Mukaya": "109",
  "mukhari": "110",
  "Mukhari": "110",
  "mukkuvan": "320",
  "Mukkuvan": "111",
  "mundala": "263",
  "Mundala": "263",
  "muslims": "323",
  "Muslims": "323",
  "muvari": "112",
  "Muvari": "112",
  "nadarbelongingtochristianreligiousdenominationsotherthansiuc": "324",
  "nadar belonging to christian religious denominations other than siuc": "324",
  "Nadar belonging to Christian religious denominations other than SIUC": "324",
  "naicken": "113",
  "Naicken": "113",
  "nalkadaya": "265",
  "Nalkadaya": "265",
  "notmentioned": "393",
  "not mentioned": "393",
  "Not Mentioned": "393",
  "other": "268",
  "Other": "268",
  "padmasali": "120",
  "Padmasali": "120",
  "pallan": "223",
  "Pallan": "223",
  "paniyan": "383",
  "Paniyan": "383",
  "paravan": "277",
  "Paravan": "277",
  "paraya": "278",
  "Paraya": "278",
  "parayan": "279",
  "Parayan": "279",
  "pathiyan": "281",
  "Pathiyan": "281",
  "perumannan": "282",
  "Perumannan": "282",
  "perumkollen": "129",
  "Perumkollen": "129",
  "pulaya": "284",
  "Pulaya": "284",
  "pulayan": "286",
  "Pulayan": "286",
  "pulluvan": "288",
  "Pulluvan": "288",
  "rajapuri": "131",
  "Rajapuri": "131",
  "siuc": "326",
  "SIUC": "326",
  "sadhuchetty": "132",
  "sadhu chetty": "132",
  "Sadhu Chetty": "132",
  "saliyas": "136",
  "Saliyas": "136",
  "sambava": "293",
  "Sambava": "293",
  "scheduledtribeslakshadweep": "393",
  "scheduled tribes (lakshadweep)": "393",
  "Scheduled Tribes (Lakshadweep)": "393",
  "sidhanar": "298",
  "Sidhanar": "298",
  "thandan": "301",
  "Thandan": "301",
  "thattan": "144",
  "Thattan": "144",
  "thiyyas": "169",
  "Thiyyas": "327",
  "thiyyaswhoareknownasthandanintheerstwhilecochinandmalabarareas": "327",
  "thiyyas (who are known as thandan, in the erstwhile cochin and malabar areas)": "327",
  "Thiyyas (who are known as Thandan, in the erstwhile Cochin and Malabar areas)": "327",
  "uraly": "391",
  "Uraly": "391",
  "vakkaliga": "155",
  "Vakkaliga": "155",
  "valan": "157",
  "Valan": "157",
  "valluvan": "304",
  "Valluvan": "304",
  "vanikavaisya": "160",
  "vanika vaisya": "160",
  "Vanika Vaisya": "160",
  "vaniya": "161",
  "Vaniya": "161",
  "vaniyan": "162",
  "Vaniyan": "162",
  "vannan": "305",
  "Vannan": "305",
  "vannathan": "163",
  "Vannathan": "163",
  "veerasaivas": "164",
  "veera saivas": "164",
  "Veera Saivas": "164",
  "velan": "306",
  "Velan": "306",
  "veluthedan": "166",
  "Veluthedan": "166",
  "veluthedathunair": "167",
  "veluthedathu nair": "167",
  "Veluthedathu Nair": "167",
  "vettakuruman": "392",
  "vetta kuruman": "392",
  "Vetta Kuruman": "392",
  "vettuvan": "308",
  "Vettuvan": "308",
  "vilakkathalavan": "169",
  "Vilakkathalavan": "169",
  "vilakkithalanair": "170",
  "vilakkithala nair": "170",
  "Vilakkithala Nair": "170",
  "viswakarmas": "175",
  "Viswakarmas": "175",
  "wynadanchetty": "176",
  "WynadanChetty": "176",
  "yadava": "177",
  "Yadava": "177",
  "yogi": "180",
  "Yogi": "180",
  "nair": "1",
  "muslim": "168",
  "thiyya": "169",
  "ezhava": "169"
};

export const STREAM_LOOKUP = {
  "commerce": {"id":"2","name":"Commerce"},
  "humanities": {"id":"3","name":"Humanities"},
  "science": {"id":"1","name":"Science"}
};

export const QUALIFICATION_LOOKUP = {
  "hsekerala": {"facultyId":"2","name":"HSE - Kerala"},
  "hse - kerala": {"facultyId":"2","name":"HSE - Kerala"},
  "cbse": {"facultyId":"2","name":"CBSE"},
  "vhsekeralahsensqf": {"facultyId":"2","name":"VHSE - Kerala/HSE NSQF"},
  "vhse - kerala/hse nsqf": {"facultyId":"2","name":"VHSE - Kerala/HSE NSQF"},
  "others": {"facultyId":"7","name":"Others"},
  "isc": {"facultyId":"2","name":"ISC"}
};

export const MAX_PROGRAM_TERMS = 10;

const ROMAN_NUMERALS = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X'];

export function extractPortalProgramName(fullTerm) {
  const str = String(fullTerm || '').trim();
  if (!str) return '';
  const m = str.match(/^(.*?)-([^-]*\bSEMESTER\b[^-]*)$/i);
  return m ? m[1].trim() : str;
}

export function extractAdmissionYear(input) {
  const str = String(input || '').trim();
  if (!str) return '';
  const exact = str.match(/^(20\d{2})$/);
  if (exact) return exact[1];
  const delimited = str.match(/[-_\s/](20\d{2})(?:[-_\s/]|$)/);
  if (delimited) return delimited[1];
  const anyYear = str.match(/\b(20\d{2})\b/);
  return anyYear ? anyYear[1] : '';
}

export function getProgramIdentityKey(entry) {
  const normName = normalizeLookupKey(entry?.pgmName || entry?.name);
  const admYear = extractAdmissionYear(entry?.admissionYear || entry?.portalProgramName || entry?.name);
  return admYear ? `${normName}::${admYear}` : normName;
}

export function extractProgramTermLabel(fullTerm) {
  const str = String(fullTerm || '').trim();
  if (!str) return '';
  const m = str.match(/^(.*?)-([^-]*\bSEMESTER\b[^-]*)$/i);
  return m ? m[2].trim() : str;
}

export function parseProgramTermMetadata(termInput) {
  if (termInput && typeof termInput === 'object') {
    const name = String(termInput.name || termInput.termName || '').trim();
    const explicitYear = String(termInput.year || termInput.programYear || '').trim();
    const explicitTerm = String(termInput.term || termInput.programTerm || '').trim();
    const extracted = parseProgramTermMetadata(name);
    return {
      year: explicitYear || extracted.year,
      term: explicitTerm || extracted.term,
      name
    };
  }
  const name = String(termInput || '').trim();
  if (!name) return { year: '', term: '', name: '' };
  const tail = extractProgramTermLabel(name);
  const yearMatch = tail.match(/\b(Year\s+[IVX0-9]+)\b/i) || name.match(/\b(Year\s+[IVX0-9]+)\b/i);
  const semMatch = tail.match(/\b(SEMESTER\s+[IVX0-9]+)\b/i) || name.match(/\b(SEMESTER\s+[IVX0-9]+)\b/i);
  return {
    year: yearMatch ? yearMatch[1].replace(/\s+/g, ' ').trim() : '',
    term: semMatch ? semMatch[1].toUpperCase().replace(/\s+/g, ' ').trim() : '',
    name
  };
}

export function suggestNextProgramTerm(portalProgramName = '', currentTermDetails = []) {
  const idx = Array.isArray(currentTermDetails) ? currentTermDetails.length : 0;
  const clampedIdx = Math.max(0, Math.min(MAX_PROGRAM_TERMS - 1, idx));
  const yearRoman = ROMAN_NUMERALS[Math.floor(clampedIdx / 2)] || String(Math.floor(clampedIdx / 2) + 1);
  const semRoman = ROMAN_NUMERALS[clampedIdx] || String(clampedIdx + 1);
  const nextYear = `Year ${yearRoman}`;
  const nextTerm = `SEMESTER ${semRoman}`;

  const lastEntry = idx > 0 ? currentTermDetails[idx - 1] : null;
  const lastName = String((typeof lastEntry === 'object' ? lastEntry?.name : lastEntry) || '').trim();
  let suggestedName;
  if (lastName && /\bYear\s+[IVX0-9]+\s+SEMESTER\s+[IVX0-9]+\b/i.test(lastName)) {
    suggestedName = lastName.replace(/\bYear\s+[IVX0-9]+\s+SEMESTER\s+[IVX0-9]+\b/i, `${nextYear} ${nextTerm}`);
  } else if (lastName && /\bSEMESTER\s+[IVX0-9]+\b/i.test(lastName)) {
    suggestedName = lastName.replace(/\bSEMESTER\s+[IVX0-9]+\b/i, nextTerm);
  } else {
    const cleanPortal = String(portalProgramName || '').trim();
    suggestedName = cleanPortal ? `${cleanPortal}-` : '';
  }

  return {
    year: nextYear,
    term: nextTerm,
    name: suggestedName
  };
}

export function normalizeProgramEntry(entry) {
  if (!entry || typeof entry !== 'object') {
    return { pgmName: '', admissionYear: '', code: '', workflowId: '', portalProgramName: '', terms: [], termDetails: [], name: '' };
  }
  const pgmName = String(entry.pgmName || '').trim();
  const code = String(entry.code || '').trim();
  const workflowId = String(entry.workflowId !== undefined && entry.workflowId !== null ? entry.workflowId : '').trim();

  const rawTermInputs = [];
  if (Array.isArray(entry.termDetails) && entry.termDetails.length > 0) {
    for (const td of entry.termDetails) rawTermInputs.push(td);
  } else if (Array.isArray(entry.terms) && entry.terms.length > 0) {
    for (const t of entry.terms) rawTermInputs.push(t);
  }
  const fallbackName = String(entry.name || '').trim();
  if (fallbackName && rawTermInputs.length === 0) {
    rawTermInputs.push(fallbackName);
  }

  const termDetails = [];
  const seenTerms = new Set();
  for (const rawInput of rawTermInputs) {
    const meta = parseProgramTermMetadata(rawInput);
    if (!meta.name) continue;
    const key = meta.name.toLowerCase();
    if (!seenTerms.has(key)) {
      seenTerms.add(key);
      termDetails.push(meta);
      if (termDetails.length >= MAX_PROGRAM_TERMS) break;
    }
  }

  const terms = termDetails.map(d => d.name);
  const primaryTerm = terms[0] || fallbackName;
  const portalProgramName = String(entry.portalProgramName || '').trim() || extractPortalProgramName(primaryTerm);
  const admissionYear = String(entry.admissionYear || '').trim() ||
    extractAdmissionYear(portalProgramName) ||
    extractAdmissionYear(primaryTerm) ||
    extractAdmissionYear(pgmName);

  return {
    pgmName,
    admissionYear,
    code,
    workflowId,
    portalProgramName,
    terms,
    termDetails,
    name: primaryTerm
  };
}

export const KANNUR_PROGRAMMES = [
  {
    "pgmName": "Five Year Integrated Masters Programme in  Clinical Psychology",
    "code": "PFPSYGS25",
    "workflowId": "151",
    "name": "Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Masters Programme in Commerce",
    "code": "PFCOMGS25",
    "workflowId": "148",
    "name": "Five Year Integrated Masters Programme in Commerce(with Credits)-Regular-FYIMP-2025-Commerce-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Masters Programme in Computational science",
    "code": "PFCLSGS25",
    "workflowId": "149",
    "name": "Five Year Integrated Masters Programme in Computational science(with Credits)-Regular-FYIMP-2025-Computational Sciences-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Masters Programme in  Geography",
    "code": "PFGEOGS25",
    "workflowId": "152",
    "name": "Five Year Integrated Masters Programme in Geography(with Credits)-Regular-FYIMP-2025-Geography-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Masters Programme in Music",
    "code": "PFMUSGA25",
    "workflowId": "153",
    "name": "Five Year Integrated Masters Programme in Music(with Credits)-Regular-FYIMP-2025-Music-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Masters Programme in Physical Education and Sports",
    "code": "PFPESGS25",
    "workflowId": "150",
    "name": "Five Year Integrated Masters Programme in Physical Education and Sports (IMPES)(with Credits)-Regular-FYIMP-2025-Physical Education and Sports-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Masters Programme in  Business Administration",
    "code": "PFMBAGA25",
    "workflowId": "162",
    "name": "Five Year Integrated Masters Programme in Business Administration(with Credits)-Regular-FYIMP-2025-Business Administration-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Masters Programme in Anthropological sciences",
    "code": "PFANTGS25",
    "workflowId": "154",
    "name": "Five Year Integrated Masters Programme in Anthropological sciences(with Credits)-Regular-FYIMP-2025-Anthropological Sciences-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Masters Programme in English Studies",
    "code": "PFENGGA25",
    "workflowId": "155",
    "name": "Five Year Integrated Masters Programme in English Studies(with Credits)-Regular-FYIMP-2025-English Studies-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Masters Programme in Envirnmental Sciences",
    "code": "PFEVSGS25",
    "workflowId": "156",
    "name": "Five Year Integrated Masters Programme in Envirnmental Sciences(with Credits)-Regular-FYIMP-2025-Environmental Science-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Masters Programme in Historical Studies",
    "code": "PFHISGS25",
    "workflowId": "160",
    "name": "Five Year Integrated Masters Programme in Historical Studies(with Credits)-Regular-FYIMP-2025-Historical Studies-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Masters Programme in Mathematical Sciences",
    "code": "PFMATGS25",
    "workflowId": "160",
    "name": "Five Year Integrated Masters Programme in Historical Studies(with Credits)-Regular-FYIMP-2025-Historical Studies-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Masters Programme in Physical Science",
    "code": "PFPLSGS25",
    "workflowId": "159",
    "name": "Five Year Integrated Masters Programme in Physical Science(with Credits)-Regular-FYIMP-2025-Physical Science-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Masters Programme in Social Science with Specialization  in Economics",
    "code": "PFSSEGS25",
    "workflowId": "161",
    "name": "Five Year Integrated Masters Programme in Social Science with Specialization  in Economics(with Credits)-Regular-FYIMP-2025-Economics-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "Five Year Integrated Programe in Master of Computer Application",
    "code": "PFMCAGS25",
    "workflowId": "158",
    "name": "Five Year Integrated Programe in Master of Computer Application(with Credits)-Regular-FYIMP-2025-Computer Application-FYIMP Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Kannada",
    "code": "UCAKANGS25",
    "workflowId": "82",
    "name": "Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BCom Co-operation",
    "code": "UCCCCOGS25",
    "workflowId": "96",
    "name": "Bachelor of Commerce(Co-operation)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BTTM",
    "code": "UCBTTMGS25",
    "workflowId": "131",
    "name": "Bachelor of Travel and Tourism management(with Credits)-Regular-FYUGP-2025-Travel and Tourism Management-BTTM Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Arabic",
    "code": "UCAARBGS25",
    "workflowId": "72",
    "name": "Bachelor of Arts in Arabic(with Credits)-Regular-FYUGP-2025-Arabic-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Economics",
    "code": "UCAECOGS25",
    "workflowId": "76",
    "name": "Bachelor of Arts in Economics(with Credits)-Regular-FYUGP-2025-Economics-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA English",
    "code": "UCAENGGS25",
    "workflowId": "77",
    "name": "Bachelor of Arts in English(with Credits)-Regular-FYUGP-2025-English-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA History",
    "code": "UCAHISGS25",
    "workflowId": "81",
    "name": "Bachelor of Arts in History(with Credits)-Regular-FYUGP-2025-History-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Chemistry",
    "code": "UCSCHEGS25",
    "workflowId": "133",
    "name": "Bachelor of  Science  in Chemistry(with Credits)-Regular-FYUGP-2025-Chemistry-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Computer Science",
    "code": "UCSCSCGS25",
    "workflowId": "110",
    "name": "Bachelor of Science in Computer Science (with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Geology",
    "code": "UCSGELGS25",
    "workflowId": "118",
    "name": "Bachelor of Science in Geology(with Credits)-Regular-FYUGP-2025-Geology-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Mathematics",
    "code": "UCSMATGS25",
    "workflowId": "122",
    "name": "Bachelor of Science in Mathematics(with Credits)-Regular-FYUGP-2025-Mathematics-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Physics",
    "code": "UCSPHYGS25",
    "workflowId": "134",
    "name": "Bachelor of  Science in Physics(with Credits)-Regular-FYUGP-2025-Physics-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Zoology",
    "code": "UCSZLYGS25",
    "workflowId": "129",
    "name": "Bachelor of Science in Zoology(with Credits)-Regular-FYUGP-2025-Zoology-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Functional English",
    "code": "UCAFENGS25",
    "workflowId": "78",
    "name": "Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2025-Functional English-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Malayalam",
    "code": "UCAMALGS25",
    "workflowId": "83",
    "name": "Bachelor of Arts in Malayalam(with Credits)-Regular-FYUGP-2025-Malayalam-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Economics(Mathematical Economics))",
    "code": "UCAECOGS25",
    "workflowId": "76",
    "name": "Bachelor of Arts in Economics(with Credits)-Regular-FYUGP-2025-Economics-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Hindi",
    "code": "UCAHINGS25",
    "workflowId": "80",
    "name": "Bachelor of Arts in Hindi(with Credits)-Regular-FYUGP-2025-Hindi-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Urdu and Islamic History",
    "code": "UCAURDISHGS25",
    "workflowId": "89",
    "name": "Bachelor of Arts in Urdu and Islamic History(with Credits)-Regular-FYUGP-2025-Urdu and Islamic History-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Political Science",
    "code": "UCAPOSGS25",
    "workflowId": "85",
    "name": "Bachelor of Arts in Political Science(with Credits)-Regular-FYUGP-2025-Political Science-BA SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Sanskrit",
    "code": "UCASANGS25",
    "workflowId": "86",
    "name": "Bachelor of Arts in Sanskrit(with Credits)-Regular-FYUGP-2025-Sanskrit-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Statistics",
    "code": "UCSSTAGS25",
    "workflowId": "128",
    "name": "Bachelor of Science in Statistics(with Credits)-Regular-FYUGP-2025-Statistics-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BBA Business Administration",
    "code": "UCCAAMGS25",
    "workflowId": "95",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Computational Mathematics",
    "code": "UCSCLMGS25",
    "workflowId": "109",
    "name": "Bachelor of Science in Computational Mathematics(with Credits)-Regular-FYUGP-2025-Computational Mathematics-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Arabic and Islamic History",
    "code": "UCAARBISHGS25",
    "workflowId": "71",
    "name": "Bachelor of Arts in Arabic and Islamic History(with Credits)-Regular-FYUGP-2025-Arabic and Islamic History-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BCA Computer Applications",
    "code": "UCSBCAGS25",
    "workflowId": "104",
    "name": "Bachelor of Computer Application(with Credits)-Regular-FYUGP-2025-Computer Application-BCA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Development Economics",
    "code": "UCADECGS25",
    "workflowId": "75",
    "name": "Bachelor of Arts in Development Economics(with Credits)-Regular-FYUGP-2025-Development Economics-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Life Sciences(Zoology) & Computational Biology",
    "code": "UCSZCBGS25",
    "workflowId": "121",
    "name": "Bachelor of Science in Life Sciences (Zoology ) & Computational Biology(with Credits)-Regular-FYUGP-2025-Life Sciences(Zoology) & Computational Biology-BSC Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Botany",
    "code": "UCSBOTGS25",
    "workflowId": "108",
    "name": "Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2025-Botany-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BCom Finance",
    "code": "UCCCFNGS25",
    "workflowId": "100",
    "name": "Bachelor of Commerce(Finance)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Microbiology",
    "code": "UCSMBGGS25",
    "workflowId": "123",
    "name": "Bachelor of Science in Microbiology(with Credits)-Regular-FYUGP-2025-Microbiology-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Polymer Chemistry",
    "code": "UCSPLCGS25",
    "workflowId": "125",
    "name": "Bachelor of Science in Polymer Chemistry(with Credits)-Regular-FYUGP-2025-Polymer Chemistry-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BBA Business Administration(Un-Aided)",
    "code": "UCCAAMGS25",
    "workflowId": "95",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BCom with Computer Application",
    "code": "UCCCOMCAGS25",
    "workflowId": "97",
    "name": "Bachelor of Commerce(Computer Application)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Social Sciences - Economics",
    "code": "UCASSEGS25",
    "workflowId": "88",
    "name": "Bachelor of Arts in Social Science-Economics(with Credits)-Regular-FYUGP-2025-Social Science-Economics-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BBA TTM",
    "code": "UCCAAMGS25",
    "workflowId": "94",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA-TTM-BBA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Biotechnology",
    "code": "UCSBITGS25",
    "workflowId": "107",
    "name": "Bachelor of Science in Biotechnology(with Credits)-Regular-FYUGP-2025-Biotechnology-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Psychology",
    "code": "UCSPSYGS25",
    "workflowId": "127",
    "name": "Bachelor of Science in Psychology(with Credits)-Regular-FYUGP-2025-Psychology-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Geography",
    "code": "UCSGEGGS25",
    "workflowId": "116",
    "name": "Bachelor of Science in Geography(with Credits)-Regular-FYUGP-2025-Geography-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSW Bachelor of Social Work",
    "code": "UCBBSWGS25",
    "workflowId": "130",
    "name": "Bachelor of Social Work(with Credits)-Regular-FYUGP-2025-BSW-BSW Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BBA Aviation and Hospitality",
    "code": "UCCAVHGS25",
    "workflowId": "91",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation & Hospitality-BBA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BCom Logistics",
    "code": "UCCCLGGS25",
    "workflowId": "101",
    "name": "Bachelor of Commerce(Logistics)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BBA Hospital Administration",
    "code": "UCCAAMGS25",
    "workflowId": "93",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Hospital Administration-BBA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Bio Chemistry",
    "code": "UCSBICGS25",
    "workflowId": "106",
    "name": "Bachelor of Science in Biochemistry(with Credits)-Regular-FYUGP-2025-Biochemistry-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Food Technology",
    "code": "UCSFTYGS25",
    "workflowId": "114",
    "name": "Bachelor of Science in Food Technology(with Credits)-Regular-FYUGP-2025-Food Technology-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc  Artificial Intelligence and Machine Learning",
    "code": "UCSAIMLGS25",
    "workflowId": "105",
    "name": "Bachelor of Science in Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Artificial Intelligence and Machine Learning-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Cyber Security",
    "code": "UCSCSCYS25",
    "workflowId": "164",
    "name": "Bachelor of Science in Cyber Security(with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Data Analytics",
    "code": "UCSDATAGS25",
    "workflowId": "165",
    "name": "Bachelor of Science in Data Analytics(with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSC Mathematics for Machine Learning & Data Science",
    "code": "UCCMMDGS26",
    "workflowId": "507",
    "name": "Bachelor of Science in Mathematics for Machine Learning and Data Science(with Credits)-Regular-FYUGP-2026-Mathematics-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BBA Logistics",
    "code": "UCCBLOGS25",
    "workflowId": "90",
    "name": "Bachelor of Business Administration - Logistics(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Electronics",
    "code": "UCSELEGS25",
    "workflowId": "113",
    "name": "Bachelor of Science in Electronics(with Credits)-Regular-FYUGP-2025-Electronics-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Afzal-Ul-Ulama",
    "code": "UCAAFUGS25",
    "workflowId": "70",
    "name": "Bachelor of Arts in Afzal-Ul-Ulama(with Credits)-Regular-FYUGP-2025-Afzal-Ul-Ulama-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Costume and Fashion Designing",
    "code": "UCSCFDGS25",
    "workflowId": "112",
    "name": "Bachelor of Science in Costume and Fashion Designing(with Credits)-Regular-FYUGP-2025-Costume and Fashion Designing-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc.Hotel Management and Catering Science",
    "code": "UCSHMCGS25",
    "workflowId": "119",
    "name": "Bachelor of Science in Hotel Management and Catering Science(with Credits)-Regular-FYUGP-2025-Hotel Management and Catering Science-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BBA Aviation & Airport Management",
    "code": "UCCAAMGS25",
    "workflowId": "92",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation and Airport Management-BBA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Geoinformatics and Remote Sensing",
    "code": "UCSGRSGS25",
    "workflowId": "117",
    "name": "Bachelor of Science in Geoinformatics and Remote Sensing(with Credits)-Regular-FYUGP-2025-Geoinformatics and Remote Sensing-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP Bcom Finance with Forensic Accounting",
    "code": "UCCCFFAGS25",
    "workflowId": "99",
    "name": "Bachelor of Commerce(Finance With Forensic Accounting)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Philosophy",
    "code": "UCAPHLGS25",
    "workflowId": "84",
    "name": "Bachelor of Arts in Philosophy(with Credits)-Regular-FYUGP-2025-Philosophy-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Plant Science",
    "code": "UCSPLSGS25",
    "workflowId": "124",
    "name": "Bachelor of Science in Plant Science(with Credits)-Regular-FYUGP-2025-Plant Science-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Functional Hindi",
    "code": "UCAFHIGS25",
    "workflowId": "79",
    "name": "Bachelor of Arts in Functional Hindi(with Credits)-Regular-FYUGP-2025-Functional Hindi-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Forestry",
    "code": "UCSFORGS25",
    "workflowId": "115",
    "name": "Bachelor of Science in Forestry(with Credits)-Regular-FYUGP-2025-Forestry-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BMMC Bachelor of Multimedia & Communication",
    "code": "UCBJMCGS25",
    "workflowId": "132",
    "name": "Bachelor of  Journalism with Multimedia and Communication (with Credits)-Regular-FYUGP-2025-BJMC-BJMC Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP Bcom Data Analytics",
    "code": "UCCCOMDAGS25",
    "workflowId": "98",
    "name": "Bachelor of Commerce(Data Analytics )(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BCom Marketing",
    "code": "UCCCMKGS25",
    "workflowId": "102",
    "name": "Bachelor of Commerce(Marketing)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Social Sciences",
    "code": "UCASSHGS25",
    "workflowId": "87",
    "name": "Bachelor of Arts in Social Science - History(with Credits)-Regular-FYUGP-2025-Social Science - History-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Psychology and Neurosciences",
    "code": "UCSPNSGS25",
    "workflowId": "126",
    "name": "Bachelor of Science in Psychology and Neurosciences(with Credits)-Regular-FYUGP-2025-Psychology and Neurosciences-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Interior Designing and Furnishing",
    "code": "UCSIDFGS25",
    "workflowId": "120",
    "name": "Bachelor of Science in Interior Designing & Furnishing(with Credits)-Regular-FYUGP-2025-Interior Designing & Furnishing-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSC Nutrition & Dietetics",
    "code": "UCSBNDGS26",
    "workflowId": "508",
    "name": "Bachelor of Science in Nutrition and Dietetics(with Credits)-Regular-FYUGP-2026-Nutrition and Dietetics-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BCA Artificial Intelligence",
    "code": "UCSBCAAIGS25",
    "workflowId": "103",
    "name": "Bachelor of Computer Application Artificial Intelligence(with Credits)-Regular-FYUGP-2025-Computer Application-BCA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc.Computer Science with AI & Machine learning",
    "code": "UCSCSAIGS25",
    "workflowId": "111",
    "name": "Bachelor of Science in Computer Science with Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Computer Science with Artificial Intelligence and Machine Learning-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BCA Data Science",
    "code": "UCCBDSGS26",
    "workflowId": "504",
    "name": "Bachelor of Computer Application Data Science(with Credits)-Regular-FYUGP-2026-Computer Application-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Data Science and Logistics",
    "code": "UCCDSLGS26",
    "workflowId": "505",
    "name": "Bachelor of Science Data Science & Logistics(with Credits)-Regular-FYUGP-2026-Data Science & Logistics-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BSc Data Science",
    "code": "UCCDASGS26",
    "workflowId": "506",
    "name": "Bachelor of Science in Data Science(with Credits)-Regular-FYUGP-2026-Data Science-BSc Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Bharathanatyam",
    "code": "UCABHAGS25",
    "workflowId": "73",
    "name": "Bachelor of  Arts in Bharatanatyam(with Credits)-Regular-FYUGP-2025-Bharatanatyam-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BA Music(Karnatic)",
    "code": "UCACNMS25",
    "workflowId": "74",
    "name": "Bachelor of  Arts in Carnatic Music(with Credits)-Regular-FYUGP-2025-Carnatic Music-BA Year I SEMESTER I"
  },
  {
    "pgmName": "FYUGP BCom with Computer Application - Special",
    "code": "UCCCMCASPGS25",
    "workflowId": "135",
    "name": "Bachelor of Commerce(Computer Application) - Special Batch(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  }
].map(normalizeProgramEntry);

export const PROGRAM_LOOKUP = {
  "fyugpbcombusinessanalytics": {
    "code": "UCCCOMDAGS25",
    "workflowId": "98",
    "pgmName": "FYUGP BCom Business Analytics",
    "name": "Bachelor of Commerce(Data Analytics )(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },

  "fiveyearintegratedmastersprogrammeinclinicalpsychology": {
    "pgmName": "Five Year Integrated Masters Programme in  Clinical Psychology",
    "code": "PFPSYGS25",
    "workflowId": "151",
    "name": "Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in  clinical psychology": {
    "pgmName": "Five Year Integrated Masters Programme in  Clinical Psychology",
    "code": "PFPSYGS25",
    "workflowId": "151",
    "name": "Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinclinicalpsychologywithcreditsregularfyimp2025clinicalpsychologyfyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Masters Programme in  Clinical Psychology",
    "code": "PFPSYGS25",
    "workflowId": "151",
    "name": "Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in clinical psychology(with credits)-regular-fyimp-2025-clinical psychology-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Masters Programme in  Clinical Psychology",
    "code": "PFPSYGS25",
    "workflowId": "151",
    "name": "Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology-FYIMP Year I SEMESTER I"
  },
  "pfpsygs25": {
    "pgmName": "Five Year Integrated Masters Programme in  Clinical Psychology",
    "code": "PFPSYGS25",
    "workflowId": "151",
    "name": "Five Year Integrated Masters Programme in Clinical Psychology(with Credits)-Regular-FYIMP-2025-Clinical Psychology-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeincommerce": {
    "pgmName": "Five Year Integrated Masters Programme in Commerce",
    "code": "PFCOMGS25",
    "workflowId": "148",
    "name": "Five Year Integrated Masters Programme in Commerce(with Credits)-Regular-FYIMP-2025-Commerce-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in commerce": {
    "pgmName": "Five Year Integrated Masters Programme in Commerce",
    "code": "PFCOMGS25",
    "workflowId": "148",
    "name": "Five Year Integrated Masters Programme in Commerce(with Credits)-Regular-FYIMP-2025-Commerce-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeincommercewithcreditsregularfyimp2025commercefyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Masters Programme in Commerce",
    "code": "PFCOMGS25",
    "workflowId": "148",
    "name": "Five Year Integrated Masters Programme in Commerce(with Credits)-Regular-FYIMP-2025-Commerce-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in commerce(with credits)-regular-fyimp-2025-commerce-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Masters Programme in Commerce",
    "code": "PFCOMGS25",
    "workflowId": "148",
    "name": "Five Year Integrated Masters Programme in Commerce(with Credits)-Regular-FYIMP-2025-Commerce-FYIMP Year I SEMESTER I"
  },
  "pfcomgs25": {
    "pgmName": "Five Year Integrated Masters Programme in Commerce",
    "code": "PFCOMGS25",
    "workflowId": "148",
    "name": "Five Year Integrated Masters Programme in Commerce(with Credits)-Regular-FYIMP-2025-Commerce-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeincomputationalscience": {
    "pgmName": "Five Year Integrated Masters Programme in Computational science",
    "code": "PFCLSGS25",
    "workflowId": "149",
    "name": "Five Year Integrated Masters Programme in Computational science(with Credits)-Regular-FYIMP-2025-Computational Sciences-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in computational science": {
    "pgmName": "Five Year Integrated Masters Programme in Computational science",
    "code": "PFCLSGS25",
    "workflowId": "149",
    "name": "Five Year Integrated Masters Programme in Computational science(with Credits)-Regular-FYIMP-2025-Computational Sciences-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeincomputationalsciencewithcreditsregularfyimp2025computationalsciencesfyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Masters Programme in Computational science",
    "code": "PFCLSGS25",
    "workflowId": "149",
    "name": "Five Year Integrated Masters Programme in Computational science(with Credits)-Regular-FYIMP-2025-Computational Sciences-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in computational science(with credits)-regular-fyimp-2025-computational sciences-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Masters Programme in Computational science",
    "code": "PFCLSGS25",
    "workflowId": "149",
    "name": "Five Year Integrated Masters Programme in Computational science(with Credits)-Regular-FYIMP-2025-Computational Sciences-FYIMP Year I SEMESTER I"
  },
  "pfclsgs25": {
    "pgmName": "Five Year Integrated Masters Programme in Computational science",
    "code": "PFCLSGS25",
    "workflowId": "149",
    "name": "Five Year Integrated Masters Programme in Computational science(with Credits)-Regular-FYIMP-2025-Computational Sciences-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeingeography": {
    "pgmName": "Five Year Integrated Masters Programme in  Geography",
    "code": "PFGEOGS25",
    "workflowId": "152",
    "name": "Five Year Integrated Masters Programme in Geography(with Credits)-Regular-FYIMP-2025-Geography-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in  geography": {
    "pgmName": "Five Year Integrated Masters Programme in  Geography",
    "code": "PFGEOGS25",
    "workflowId": "152",
    "name": "Five Year Integrated Masters Programme in Geography(with Credits)-Regular-FYIMP-2025-Geography-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeingeographywithcreditsregularfyimp2025geographyfyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Masters Programme in  Geography",
    "code": "PFGEOGS25",
    "workflowId": "152",
    "name": "Five Year Integrated Masters Programme in Geography(with Credits)-Regular-FYIMP-2025-Geography-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in geography(with credits)-regular-fyimp-2025-geography-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Masters Programme in  Geography",
    "code": "PFGEOGS25",
    "workflowId": "152",
    "name": "Five Year Integrated Masters Programme in Geography(with Credits)-Regular-FYIMP-2025-Geography-FYIMP Year I SEMESTER I"
  },
  "pfgeogs25": {
    "pgmName": "Five Year Integrated Masters Programme in  Geography",
    "code": "PFGEOGS25",
    "workflowId": "152",
    "name": "Five Year Integrated Masters Programme in Geography(with Credits)-Regular-FYIMP-2025-Geography-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinmusic": {
    "pgmName": "Five Year Integrated Masters Programme in Music",
    "code": "PFMUSGA25",
    "workflowId": "153",
    "name": "Five Year Integrated Masters Programme in Music(with Credits)-Regular-FYIMP-2025-Music-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in music": {
    "pgmName": "Five Year Integrated Masters Programme in Music",
    "code": "PFMUSGA25",
    "workflowId": "153",
    "name": "Five Year Integrated Masters Programme in Music(with Credits)-Regular-FYIMP-2025-Music-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinmusicwithcreditsregularfyimp2025musicfyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Masters Programme in Music",
    "code": "PFMUSGA25",
    "workflowId": "153",
    "name": "Five Year Integrated Masters Programme in Music(with Credits)-Regular-FYIMP-2025-Music-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in music(with credits)-regular-fyimp-2025-music-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Masters Programme in Music",
    "code": "PFMUSGA25",
    "workflowId": "153",
    "name": "Five Year Integrated Masters Programme in Music(with Credits)-Regular-FYIMP-2025-Music-FYIMP Year I SEMESTER I"
  },
  "pfmusga25": {
    "pgmName": "Five Year Integrated Masters Programme in Music",
    "code": "PFMUSGA25",
    "workflowId": "153",
    "name": "Five Year Integrated Masters Programme in Music(with Credits)-Regular-FYIMP-2025-Music-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinphysicaleducationandsports": {
    "pgmName": "Five Year Integrated Masters Programme in Physical Education and Sports",
    "code": "PFPESGS25",
    "workflowId": "150",
    "name": "Five Year Integrated Masters Programme in Physical Education and Sports (IMPES)(with Credits)-Regular-FYIMP-2025-Physical Education and Sports-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in physical education and sports": {
    "pgmName": "Five Year Integrated Masters Programme in Physical Education and Sports",
    "code": "PFPESGS25",
    "workflowId": "150",
    "name": "Five Year Integrated Masters Programme in Physical Education and Sports (IMPES)(with Credits)-Regular-FYIMP-2025-Physical Education and Sports-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinphysicaleducationandsportsimpeswithcreditsregularfyimp2025physicaleducationandsportsfyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Masters Programme in Physical Education and Sports",
    "code": "PFPESGS25",
    "workflowId": "150",
    "name": "Five Year Integrated Masters Programme in Physical Education and Sports (IMPES)(with Credits)-Regular-FYIMP-2025-Physical Education and Sports-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in physical education and sports (impes)(with credits)-regular-fyimp-2025-physical education and sports-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Masters Programme in Physical Education and Sports",
    "code": "PFPESGS25",
    "workflowId": "150",
    "name": "Five Year Integrated Masters Programme in Physical Education and Sports (IMPES)(with Credits)-Regular-FYIMP-2025-Physical Education and Sports-FYIMP Year I SEMESTER I"
  },
  "pfpesgs25": {
    "pgmName": "Five Year Integrated Masters Programme in Physical Education and Sports",
    "code": "PFPESGS25",
    "workflowId": "150",
    "name": "Five Year Integrated Masters Programme in Physical Education and Sports (IMPES)(with Credits)-Regular-FYIMP-2025-Physical Education and Sports-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinbusinessadministration": {
    "pgmName": "Five Year Integrated Masters Programme in  Business Administration",
    "code": "PFMBAGA25",
    "workflowId": "162",
    "name": "Five Year Integrated Masters Programme in Business Administration(with Credits)-Regular-FYIMP-2025-Business Administration-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in  business administration": {
    "pgmName": "Five Year Integrated Masters Programme in  Business Administration",
    "code": "PFMBAGA25",
    "workflowId": "162",
    "name": "Five Year Integrated Masters Programme in Business Administration(with Credits)-Regular-FYIMP-2025-Business Administration-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinbusinessadministrationwithcreditsregularfyimp2025businessadministrationfyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Masters Programme in  Business Administration",
    "code": "PFMBAGA25",
    "workflowId": "162",
    "name": "Five Year Integrated Masters Programme in Business Administration(with Credits)-Regular-FYIMP-2025-Business Administration-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in business administration(with credits)-regular-fyimp-2025-business administration-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Masters Programme in  Business Administration",
    "code": "PFMBAGA25",
    "workflowId": "162",
    "name": "Five Year Integrated Masters Programme in Business Administration(with Credits)-Regular-FYIMP-2025-Business Administration-FYIMP Year I SEMESTER I"
  },
  "pfmbaga25": {
    "pgmName": "Five Year Integrated Masters Programme in  Business Administration",
    "code": "PFMBAGA25",
    "workflowId": "162",
    "name": "Five Year Integrated Masters Programme in Business Administration(with Credits)-Regular-FYIMP-2025-Business Administration-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinanthropologicalsciences": {
    "pgmName": "Five Year Integrated Masters Programme in Anthropological sciences",
    "code": "PFANTGS25",
    "workflowId": "154",
    "name": "Five Year Integrated Masters Programme in Anthropological sciences(with Credits)-Regular-FYIMP-2025-Anthropological Sciences-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in anthropological sciences": {
    "pgmName": "Five Year Integrated Masters Programme in Anthropological sciences",
    "code": "PFANTGS25",
    "workflowId": "154",
    "name": "Five Year Integrated Masters Programme in Anthropological sciences(with Credits)-Regular-FYIMP-2025-Anthropological Sciences-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinanthropologicalscienceswithcreditsregularfyimp2025anthropologicalsciencesfyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Masters Programme in Anthropological sciences",
    "code": "PFANTGS25",
    "workflowId": "154",
    "name": "Five Year Integrated Masters Programme in Anthropological sciences(with Credits)-Regular-FYIMP-2025-Anthropological Sciences-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in anthropological sciences(with credits)-regular-fyimp-2025-anthropological sciences-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Masters Programme in Anthropological sciences",
    "code": "PFANTGS25",
    "workflowId": "154",
    "name": "Five Year Integrated Masters Programme in Anthropological sciences(with Credits)-Regular-FYIMP-2025-Anthropological Sciences-FYIMP Year I SEMESTER I"
  },
  "pfantgs25": {
    "pgmName": "Five Year Integrated Masters Programme in Anthropological sciences",
    "code": "PFANTGS25",
    "workflowId": "154",
    "name": "Five Year Integrated Masters Programme in Anthropological sciences(with Credits)-Regular-FYIMP-2025-Anthropological Sciences-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinenglishstudies": {
    "pgmName": "Five Year Integrated Masters Programme in English Studies",
    "code": "PFENGGA25",
    "workflowId": "155",
    "name": "Five Year Integrated Masters Programme in English Studies(with Credits)-Regular-FYIMP-2025-English Studies-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in english studies": {
    "pgmName": "Five Year Integrated Masters Programme in English Studies",
    "code": "PFENGGA25",
    "workflowId": "155",
    "name": "Five Year Integrated Masters Programme in English Studies(with Credits)-Regular-FYIMP-2025-English Studies-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinenglishstudieswithcreditsregularfyimp2025englishstudiesfyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Masters Programme in English Studies",
    "code": "PFENGGA25",
    "workflowId": "155",
    "name": "Five Year Integrated Masters Programme in English Studies(with Credits)-Regular-FYIMP-2025-English Studies-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in english studies(with credits)-regular-fyimp-2025-english studies-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Masters Programme in English Studies",
    "code": "PFENGGA25",
    "workflowId": "155",
    "name": "Five Year Integrated Masters Programme in English Studies(with Credits)-Regular-FYIMP-2025-English Studies-FYIMP Year I SEMESTER I"
  },
  "pfengga25": {
    "pgmName": "Five Year Integrated Masters Programme in English Studies",
    "code": "PFENGGA25",
    "workflowId": "155",
    "name": "Five Year Integrated Masters Programme in English Studies(with Credits)-Regular-FYIMP-2025-English Studies-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinenvirnmentalsciences": {
    "pgmName": "Five Year Integrated Masters Programme in Envirnmental Sciences",
    "code": "PFEVSGS25",
    "workflowId": "156",
    "name": "Five Year Integrated Masters Programme in Envirnmental Sciences(with Credits)-Regular-FYIMP-2025-Environmental Science-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in envirnmental sciences": {
    "pgmName": "Five Year Integrated Masters Programme in Envirnmental Sciences",
    "code": "PFEVSGS25",
    "workflowId": "156",
    "name": "Five Year Integrated Masters Programme in Envirnmental Sciences(with Credits)-Regular-FYIMP-2025-Environmental Science-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinenvirnmentalscienceswithcreditsregularfyimp2025environmentalsciencefyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Masters Programme in Envirnmental Sciences",
    "code": "PFEVSGS25",
    "workflowId": "156",
    "name": "Five Year Integrated Masters Programme in Envirnmental Sciences(with Credits)-Regular-FYIMP-2025-Environmental Science-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in envirnmental sciences(with credits)-regular-fyimp-2025-environmental science-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Masters Programme in Envirnmental Sciences",
    "code": "PFEVSGS25",
    "workflowId": "156",
    "name": "Five Year Integrated Masters Programme in Envirnmental Sciences(with Credits)-Regular-FYIMP-2025-Environmental Science-FYIMP Year I SEMESTER I"
  },
  "pfevsgs25": {
    "pgmName": "Five Year Integrated Masters Programme in Envirnmental Sciences",
    "code": "PFEVSGS25",
    "workflowId": "156",
    "name": "Five Year Integrated Masters Programme in Envirnmental Sciences(with Credits)-Regular-FYIMP-2025-Environmental Science-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinhistoricalstudies": {
    "pgmName": "Five Year Integrated Masters Programme in Historical Studies",
    "code": "PFHISGS25",
    "workflowId": "160",
    "name": "Five Year Integrated Masters Programme in Historical Studies(with Credits)-Regular-FYIMP-2025-Historical Studies-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in historical studies": {
    "pgmName": "Five Year Integrated Masters Programme in Historical Studies",
    "code": "PFHISGS25",
    "workflowId": "160",
    "name": "Five Year Integrated Masters Programme in Historical Studies(with Credits)-Regular-FYIMP-2025-Historical Studies-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinhistoricalstudieswithcreditsregularfyimp2025historicalstudiesfyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Masters Programme in Mathematical Sciences",
    "code": "PFMATGS25",
    "workflowId": "160",
    "name": "Five Year Integrated Masters Programme in Historical Studies(with Credits)-Regular-FYIMP-2025-Historical Studies-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in historical studies(with credits)-regular-fyimp-2025-historical studies-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Masters Programme in Mathematical Sciences",
    "code": "PFMATGS25",
    "workflowId": "160",
    "name": "Five Year Integrated Masters Programme in Historical Studies(with Credits)-Regular-FYIMP-2025-Historical Studies-FYIMP Year I SEMESTER I"
  },
  "pfhisgs25": {
    "pgmName": "Five Year Integrated Masters Programme in Historical Studies",
    "code": "PFHISGS25",
    "workflowId": "160",
    "name": "Five Year Integrated Masters Programme in Historical Studies(with Credits)-Regular-FYIMP-2025-Historical Studies-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinmathematicalsciences": {
    "pgmName": "Five Year Integrated Masters Programme in Mathematical Sciences",
    "code": "PFMATGS25",
    "workflowId": "160",
    "name": "Five Year Integrated Masters Programme in Historical Studies(with Credits)-Regular-FYIMP-2025-Historical Studies-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in mathematical sciences": {
    "pgmName": "Five Year Integrated Masters Programme in Mathematical Sciences",
    "code": "PFMATGS25",
    "workflowId": "160",
    "name": "Five Year Integrated Masters Programme in Historical Studies(with Credits)-Regular-FYIMP-2025-Historical Studies-FYIMP Year I SEMESTER I"
  },
  "pfmatgs25": {
    "pgmName": "Five Year Integrated Masters Programme in Mathematical Sciences",
    "code": "PFMATGS25",
    "workflowId": "160",
    "name": "Five Year Integrated Masters Programme in Historical Studies(with Credits)-Regular-FYIMP-2025-Historical Studies-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinphysicalscience": {
    "pgmName": "Five Year Integrated Masters Programme in Physical Science",
    "code": "PFPLSGS25",
    "workflowId": "159",
    "name": "Five Year Integrated Masters Programme in Physical Science(with Credits)-Regular-FYIMP-2025-Physical Science-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in physical science": {
    "pgmName": "Five Year Integrated Masters Programme in Physical Science",
    "code": "PFPLSGS25",
    "workflowId": "159",
    "name": "Five Year Integrated Masters Programme in Physical Science(with Credits)-Regular-FYIMP-2025-Physical Science-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinphysicalsciencewithcreditsregularfyimp2025physicalsciencefyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Masters Programme in Physical Science",
    "code": "PFPLSGS25",
    "workflowId": "159",
    "name": "Five Year Integrated Masters Programme in Physical Science(with Credits)-Regular-FYIMP-2025-Physical Science-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in physical science(with credits)-regular-fyimp-2025-physical science-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Masters Programme in Physical Science",
    "code": "PFPLSGS25",
    "workflowId": "159",
    "name": "Five Year Integrated Masters Programme in Physical Science(with Credits)-Regular-FYIMP-2025-Physical Science-FYIMP Year I SEMESTER I"
  },
  "pfplsgs25": {
    "pgmName": "Five Year Integrated Masters Programme in Physical Science",
    "code": "PFPLSGS25",
    "workflowId": "159",
    "name": "Five Year Integrated Masters Programme in Physical Science(with Credits)-Regular-FYIMP-2025-Physical Science-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinsocialsciencewithspecializationineconomics": {
    "pgmName": "Five Year Integrated Masters Programme in Social Science with Specialization  in Economics",
    "code": "PFSSEGS25",
    "workflowId": "161",
    "name": "Five Year Integrated Masters Programme in Social Science with Specialization  in Economics(with Credits)-Regular-FYIMP-2025-Economics-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in social science with specialization  in economics": {
    "pgmName": "Five Year Integrated Masters Programme in Social Science with Specialization  in Economics",
    "code": "PFSSEGS25",
    "workflowId": "161",
    "name": "Five Year Integrated Masters Programme in Social Science with Specialization  in Economics(with Credits)-Regular-FYIMP-2025-Economics-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedmastersprogrammeinsocialsciencewithspecializationineconomicswithcreditsregularfyimp2025economicsfyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Masters Programme in Social Science with Specialization  in Economics",
    "code": "PFSSEGS25",
    "workflowId": "161",
    "name": "Five Year Integrated Masters Programme in Social Science with Specialization  in Economics(with Credits)-Regular-FYIMP-2025-Economics-FYIMP Year I SEMESTER I"
  },
  "five year integrated masters programme in social science with specialization  in economics(with credits)-regular-fyimp-2025-economics-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Masters Programme in Social Science with Specialization  in Economics",
    "code": "PFSSEGS25",
    "workflowId": "161",
    "name": "Five Year Integrated Masters Programme in Social Science with Specialization  in Economics(with Credits)-Regular-FYIMP-2025-Economics-FYIMP Year I SEMESTER I"
  },
  "pfssegs25": {
    "pgmName": "Five Year Integrated Masters Programme in Social Science with Specialization  in Economics",
    "code": "PFSSEGS25",
    "workflowId": "161",
    "name": "Five Year Integrated Masters Programme in Social Science with Specialization  in Economics(with Credits)-Regular-FYIMP-2025-Economics-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedprogrameinmasterofcomputerapplication": {
    "pgmName": "Five Year Integrated Programe in Master of Computer Application",
    "code": "PFMCAGS25",
    "workflowId": "158",
    "name": "Five Year Integrated Programe in Master of Computer Application(with Credits)-Regular-FYIMP-2025-Computer Application-FYIMP Year I SEMESTER I"
  },
  "five year integrated programe in master of computer application": {
    "pgmName": "Five Year Integrated Programe in Master of Computer Application",
    "code": "PFMCAGS25",
    "workflowId": "158",
    "name": "Five Year Integrated Programe in Master of Computer Application(with Credits)-Regular-FYIMP-2025-Computer Application-FYIMP Year I SEMESTER I"
  },
  "fiveyearintegratedprogrameinmasterofcomputerapplicationwithcreditsregularfyimp2025computerapplicationfyimpyearisemesteri": {
    "pgmName": "Five Year Integrated Programe in Master of Computer Application",
    "code": "PFMCAGS25",
    "workflowId": "158",
    "name": "Five Year Integrated Programe in Master of Computer Application(with Credits)-Regular-FYIMP-2025-Computer Application-FYIMP Year I SEMESTER I"
  },
  "five year integrated programe in master of computer application(with credits)-regular-fyimp-2025-computer application-fyimp year i semester i": {
    "pgmName": "Five Year Integrated Programe in Master of Computer Application",
    "code": "PFMCAGS25",
    "workflowId": "158",
    "name": "Five Year Integrated Programe in Master of Computer Application(with Credits)-Regular-FYIMP-2025-Computer Application-FYIMP Year I SEMESTER I"
  },
  "pfmcags25": {
    "pgmName": "Five Year Integrated Programe in Master of Computer Application",
    "code": "PFMCAGS25",
    "workflowId": "158",
    "name": "Five Year Integrated Programe in Master of Computer Application(with Credits)-Regular-FYIMP-2025-Computer Application-FYIMP Year I SEMESTER I"
  },
  "fyugpbakannada": {
    "pgmName": "FYUGP BA Kannada",
    "code": "UCAKANGS25",
    "workflowId": "82",
    "name": "Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER I"
  },
  "fyugp ba kannada": {
    "pgmName": "FYUGP BA Kannada",
    "code": "UCAKANGS25",
    "workflowId": "82",
    "name": "Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER I"
  },
  "bachelorofartsinkannadawithcreditsregularfyugp2025kannadabayearisemesteri": {
    "pgmName": "FYUGP BA Kannada",
    "code": "UCAKANGS25",
    "workflowId": "82",
    "name": "Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER I"
  },
  "bachelor of arts in kannada(with credits)-regular-fyugp-2025-kannada-ba year i semester i": {
    "pgmName": "FYUGP BA Kannada",
    "code": "UCAKANGS25",
    "workflowId": "82",
    "name": "Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER I"
  },
  "ucakangs25": {
    "pgmName": "FYUGP BA Kannada",
    "code": "UCAKANGS25",
    "workflowId": "82",
    "name": "Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER I"
  },
  "fyugpbcomcooperation": {
    "pgmName": "FYUGP BCom Co-operation",
    "code": "UCCCCOGS25",
    "workflowId": "96",
    "name": "Bachelor of Commerce(Co-operation)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugp bcom co-operation": {
    "pgmName": "FYUGP BCom Co-operation",
    "code": "UCCCCOGS25",
    "workflowId": "96",
    "name": "Bachelor of Commerce(Co-operation)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelorofcommercecooperationwithcreditsregularfyugp2025commercebcomyearisemesteri": {
    "pgmName": "FYUGP BCom Co-operation",
    "code": "UCCCCOGS25",
    "workflowId": "96",
    "name": "Bachelor of Commerce(Co-operation)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelor of commerce(co-operation)(with credits)-regular-fyugp-2025-commerce-bcom year i semester i": {
    "pgmName": "FYUGP BCom Co-operation",
    "code": "UCCCCOGS25",
    "workflowId": "96",
    "name": "Bachelor of Commerce(Co-operation)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "uccccogs25": {
    "pgmName": "FYUGP BCom Co-operation",
    "code": "UCCCCOGS25",
    "workflowId": "96",
    "name": "Bachelor of Commerce(Co-operation)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugpbttm": {
    "pgmName": "FYUGP BTTM",
    "code": "UCBTTMGS25",
    "workflowId": "131",
    "name": "Bachelor of Travel and Tourism management(with Credits)-Regular-FYUGP-2025-Travel and Tourism Management-BTTM Year I SEMESTER I"
  },
  "fyugp bttm": {
    "pgmName": "FYUGP BTTM",
    "code": "UCBTTMGS25",
    "workflowId": "131",
    "name": "Bachelor of Travel and Tourism management(with Credits)-Regular-FYUGP-2025-Travel and Tourism Management-BTTM Year I SEMESTER I"
  },
  "bacheloroftravelandtourismmanagementwithcreditsregularfyugp2025travelandtourismmanagementbttmyearisemesteri": {
    "pgmName": "FYUGP BTTM",
    "code": "UCBTTMGS25",
    "workflowId": "131",
    "name": "Bachelor of Travel and Tourism management(with Credits)-Regular-FYUGP-2025-Travel and Tourism Management-BTTM Year I SEMESTER I"
  },
  "bachelor of travel and tourism management(with credits)-regular-fyugp-2025-travel and tourism management-bttm year i semester i": {
    "pgmName": "FYUGP BTTM",
    "code": "UCBTTMGS25",
    "workflowId": "131",
    "name": "Bachelor of Travel and Tourism management(with Credits)-Regular-FYUGP-2025-Travel and Tourism Management-BTTM Year I SEMESTER I"
  },
  "ucbttmgs25": {
    "pgmName": "FYUGP BTTM",
    "code": "UCBTTMGS25",
    "workflowId": "131",
    "name": "Bachelor of Travel and Tourism management(with Credits)-Regular-FYUGP-2025-Travel and Tourism Management-BTTM Year I SEMESTER I"
  },
  "fyugpbaarabic": {
    "pgmName": "FYUGP BA Arabic",
    "code": "UCAARBGS25",
    "workflowId": "72",
    "name": "Bachelor of Arts in Arabic(with Credits)-Regular-FYUGP-2025-Arabic-BA Year I SEMESTER I"
  },
  "fyugp ba arabic": {
    "pgmName": "FYUGP BA Arabic",
    "code": "UCAARBGS25",
    "workflowId": "72",
    "name": "Bachelor of Arts in Arabic(with Credits)-Regular-FYUGP-2025-Arabic-BA Year I SEMESTER I"
  },
  "bachelorofartsinarabicwithcreditsregularfyugp2025arabicbayearisemesteri": {
    "pgmName": "FYUGP BA Arabic",
    "code": "UCAARBGS25",
    "workflowId": "72",
    "name": "Bachelor of Arts in Arabic(with Credits)-Regular-FYUGP-2025-Arabic-BA Year I SEMESTER I"
  },
  "bachelor of arts in arabic(with credits)-regular-fyugp-2025-arabic-ba year i semester i": {
    "pgmName": "FYUGP BA Arabic",
    "code": "UCAARBGS25",
    "workflowId": "72",
    "name": "Bachelor of Arts in Arabic(with Credits)-Regular-FYUGP-2025-Arabic-BA Year I SEMESTER I"
  },
  "ucaarbgs25": {
    "pgmName": "FYUGP BA Arabic",
    "code": "UCAARBGS25",
    "workflowId": "72",
    "name": "Bachelor of Arts in Arabic(with Credits)-Regular-FYUGP-2025-Arabic-BA Year I SEMESTER I"
  },
  "fyugpbaeconomics": {
    "pgmName": "FYUGP BA Economics",
    "code": "UCAECOGS25",
    "workflowId": "76",
    "name": "Bachelor of Arts in Economics(with Credits)-Regular-FYUGP-2025-Economics-BA Year I SEMESTER I"
  },
  "fyugp ba economics": {
    "pgmName": "FYUGP BA Economics",
    "code": "UCAECOGS25",
    "workflowId": "76",
    "name": "Bachelor of Arts in Economics(with Credits)-Regular-FYUGP-2025-Economics-BA Year I SEMESTER I"
  },
  "bachelorofartsineconomicswithcreditsregularfyugp2025economicsbayearisemesteri": {
    "pgmName": "FYUGP BA Economics(Mathematical Economics))",
    "code": "UCAECOGS25",
    "workflowId": "76",
    "name": "Bachelor of Arts in Economics(with Credits)-Regular-FYUGP-2025-Economics-BA Year I SEMESTER I"
  },
  "bachelor of arts in economics(with credits)-regular-fyugp-2025-economics-ba year i semester i": {
    "pgmName": "FYUGP BA Economics(Mathematical Economics))",
    "code": "UCAECOGS25",
    "workflowId": "76",
    "name": "Bachelor of Arts in Economics(with Credits)-Regular-FYUGP-2025-Economics-BA Year I SEMESTER I"
  },
  "ucaecogs25": {
    "pgmName": "FYUGP BA Economics(Mathematical Economics))",
    "code": "UCAECOGS25",
    "workflowId": "76",
    "name": "Bachelor of Arts in Economics(with Credits)-Regular-FYUGP-2025-Economics-BA Year I SEMESTER I"
  },
  "fyugpbaenglish": {
    "pgmName": "FYUGP BA English",
    "code": "UCAENGGS25",
    "workflowId": "77",
    "name": "Bachelor of Arts in English(with Credits)-Regular-FYUGP-2025-English-BA Year I SEMESTER I"
  },
  "fyugp ba english": {
    "pgmName": "FYUGP BA English",
    "code": "UCAENGGS25",
    "workflowId": "77",
    "name": "Bachelor of Arts in English(with Credits)-Regular-FYUGP-2025-English-BA Year I SEMESTER I"
  },
  "bachelorofartsinenglishwithcreditsregularfyugp2025englishbayearisemesteri": {
    "pgmName": "FYUGP BA English",
    "code": "UCAENGGS25",
    "workflowId": "77",
    "name": "Bachelor of Arts in English(with Credits)-Regular-FYUGP-2025-English-BA Year I SEMESTER I"
  },
  "bachelor of arts in english(with credits)-regular-fyugp-2025-english-ba year i semester i": {
    "pgmName": "FYUGP BA English",
    "code": "UCAENGGS25",
    "workflowId": "77",
    "name": "Bachelor of Arts in English(with Credits)-Regular-FYUGP-2025-English-BA Year I SEMESTER I"
  },
  "ucaenggs25": {
    "pgmName": "FYUGP BA English",
    "code": "UCAENGGS25",
    "workflowId": "77",
    "name": "Bachelor of Arts in English(with Credits)-Regular-FYUGP-2025-English-BA Year I SEMESTER I"
  },
  "fyugpbahistory": {
    "pgmName": "FYUGP BA History",
    "code": "UCAHISGS25",
    "workflowId": "81",
    "name": "Bachelor of Arts in History(with Credits)-Regular-FYUGP-2025-History-BA Year I SEMESTER I"
  },
  "fyugp ba history": {
    "pgmName": "FYUGP BA History",
    "code": "UCAHISGS25",
    "workflowId": "81",
    "name": "Bachelor of Arts in History(with Credits)-Regular-FYUGP-2025-History-BA Year I SEMESTER I"
  },
  "bachelorofartsinhistorywithcreditsregularfyugp2025historybayearisemesteri": {
    "pgmName": "FYUGP BA History",
    "code": "UCAHISGS25",
    "workflowId": "81",
    "name": "Bachelor of Arts in History(with Credits)-Regular-FYUGP-2025-History-BA Year I SEMESTER I"
  },
  "bachelor of arts in history(with credits)-regular-fyugp-2025-history-ba year i semester i": {
    "pgmName": "FYUGP BA History",
    "code": "UCAHISGS25",
    "workflowId": "81",
    "name": "Bachelor of Arts in History(with Credits)-Regular-FYUGP-2025-History-BA Year I SEMESTER I"
  },
  "ucahisgs25": {
    "pgmName": "FYUGP BA History",
    "code": "UCAHISGS25",
    "workflowId": "81",
    "name": "Bachelor of Arts in History(with Credits)-Regular-FYUGP-2025-History-BA Year I SEMESTER I"
  },
  "fyugpbscchemistry": {
    "pgmName": "FYUGP BSc Chemistry",
    "code": "UCSCHEGS25",
    "workflowId": "133",
    "name": "Bachelor of  Science  in Chemistry(with Credits)-Regular-FYUGP-2025-Chemistry-BSc Year I SEMESTER I"
  },
  "fyugp bsc chemistry": {
    "pgmName": "FYUGP BSc Chemistry",
    "code": "UCSCHEGS25",
    "workflowId": "133",
    "name": "Bachelor of  Science  in Chemistry(with Credits)-Regular-FYUGP-2025-Chemistry-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinchemistrywithcreditsregularfyugp2025chemistrybscyearisemesteri": {
    "pgmName": "FYUGP BSc Chemistry",
    "code": "UCSCHEGS25",
    "workflowId": "133",
    "name": "Bachelor of  Science  in Chemistry(with Credits)-Regular-FYUGP-2025-Chemistry-BSc Year I SEMESTER I"
  },
  "bachelor of  science  in chemistry(with credits)-regular-fyugp-2025-chemistry-bsc year i semester i": {
    "pgmName": "FYUGP BSc Chemistry",
    "code": "UCSCHEGS25",
    "workflowId": "133",
    "name": "Bachelor of  Science  in Chemistry(with Credits)-Regular-FYUGP-2025-Chemistry-BSc Year I SEMESTER I"
  },
  "ucschegs25": {
    "pgmName": "FYUGP BSc Chemistry",
    "code": "UCSCHEGS25",
    "workflowId": "133",
    "name": "Bachelor of  Science  in Chemistry(with Credits)-Regular-FYUGP-2025-Chemistry-BSc Year I SEMESTER I"
  },
  "fyugpbsccomputerscience": {
    "pgmName": "FYUGP BSc Computer Science",
    "code": "UCSCSCGS25",
    "workflowId": "110",
    "name": "Bachelor of Science in Computer Science (with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "fyugp bsc computer science": {
    "pgmName": "FYUGP BSc Computer Science",
    "code": "UCSCSCGS25",
    "workflowId": "110",
    "name": "Bachelor of Science in Computer Science (with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "bachelorofscienceincomputersciencewithcreditsregularfyugp2025computersciencebscyearisemesteri": {
    "pgmName": "FYUGP BSc Computer Science",
    "code": "UCSCSCGS25",
    "workflowId": "110",
    "name": "Bachelor of Science in Computer Science (with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "bachelor of science in computer science (with credits)-regular-fyugp-2025-computer science-bsc year i semester i": {
    "pgmName": "FYUGP BSc Computer Science",
    "code": "UCSCSCGS25",
    "workflowId": "110",
    "name": "Bachelor of Science in Computer Science (with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "ucscscgs25": {
    "pgmName": "FYUGP BSc Computer Science",
    "code": "UCSCSCGS25",
    "workflowId": "110",
    "name": "Bachelor of Science in Computer Science (with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "fyugpbscgeology": {
    "pgmName": "FYUGP BSc Geology",
    "code": "UCSGELGS25",
    "workflowId": "118",
    "name": "Bachelor of Science in Geology(with Credits)-Regular-FYUGP-2025-Geology-BSc Year I SEMESTER I"
  },
  "fyugp bsc geology": {
    "pgmName": "FYUGP BSc Geology",
    "code": "UCSGELGS25",
    "workflowId": "118",
    "name": "Bachelor of Science in Geology(with Credits)-Regular-FYUGP-2025-Geology-BSc Year I SEMESTER I"
  },
  "bachelorofscienceingeologywithcreditsregularfyugp2025geologybscyearisemesteri": {
    "pgmName": "FYUGP BSc Geology",
    "code": "UCSGELGS25",
    "workflowId": "118",
    "name": "Bachelor of Science in Geology(with Credits)-Regular-FYUGP-2025-Geology-BSc Year I SEMESTER I"
  },
  "bachelor of science in geology(with credits)-regular-fyugp-2025-geology-bsc year i semester i": {
    "pgmName": "FYUGP BSc Geology",
    "code": "UCSGELGS25",
    "workflowId": "118",
    "name": "Bachelor of Science in Geology(with Credits)-Regular-FYUGP-2025-Geology-BSc Year I SEMESTER I"
  },
  "ucsgelgs25": {
    "pgmName": "FYUGP BSc Geology",
    "code": "UCSGELGS25",
    "workflowId": "118",
    "name": "Bachelor of Science in Geology(with Credits)-Regular-FYUGP-2025-Geology-BSc Year I SEMESTER I"
  },
  "fyugpbscmathematics": {
    "pgmName": "FYUGP BSc Mathematics",
    "code": "UCSMATGS25",
    "workflowId": "122",
    "name": "Bachelor of Science in Mathematics(with Credits)-Regular-FYUGP-2025-Mathematics-BSc Year I SEMESTER I"
  },
  "fyugp bsc mathematics": {
    "pgmName": "FYUGP BSc Mathematics",
    "code": "UCSMATGS25",
    "workflowId": "122",
    "name": "Bachelor of Science in Mathematics(with Credits)-Regular-FYUGP-2025-Mathematics-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinmathematicswithcreditsregularfyugp2025mathematicsbscyearisemesteri": {
    "pgmName": "FYUGP BSc Mathematics",
    "code": "UCSMATGS25",
    "workflowId": "122",
    "name": "Bachelor of Science in Mathematics(with Credits)-Regular-FYUGP-2025-Mathematics-BSc Year I SEMESTER I"
  },
  "bachelor of science in mathematics(with credits)-regular-fyugp-2025-mathematics-bsc year i semester i": {
    "pgmName": "FYUGP BSc Mathematics",
    "code": "UCSMATGS25",
    "workflowId": "122",
    "name": "Bachelor of Science in Mathematics(with Credits)-Regular-FYUGP-2025-Mathematics-BSc Year I SEMESTER I"
  },
  "ucsmatgs25": {
    "pgmName": "FYUGP BSc Mathematics",
    "code": "UCSMATGS25",
    "workflowId": "122",
    "name": "Bachelor of Science in Mathematics(with Credits)-Regular-FYUGP-2025-Mathematics-BSc Year I SEMESTER I"
  },
  "fyugpbscphysics": {
    "pgmName": "FYUGP BSc Physics",
    "code": "UCSPHYGS25",
    "workflowId": "134",
    "name": "Bachelor of  Science in Physics(with Credits)-Regular-FYUGP-2025-Physics-BSc Year I SEMESTER I"
  },
  "fyugp bsc physics": {
    "pgmName": "FYUGP BSc Physics",
    "code": "UCSPHYGS25",
    "workflowId": "134",
    "name": "Bachelor of  Science in Physics(with Credits)-Regular-FYUGP-2025-Physics-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinphysicswithcreditsregularfyugp2025physicsbscyearisemesteri": {
    "pgmName": "FYUGP BSc Physics",
    "code": "UCSPHYGS25",
    "workflowId": "134",
    "name": "Bachelor of  Science in Physics(with Credits)-Regular-FYUGP-2025-Physics-BSc Year I SEMESTER I"
  },
  "bachelor of  science in physics(with credits)-regular-fyugp-2025-physics-bsc year i semester i": {
    "pgmName": "FYUGP BSc Physics",
    "code": "UCSPHYGS25",
    "workflowId": "134",
    "name": "Bachelor of  Science in Physics(with Credits)-Regular-FYUGP-2025-Physics-BSc Year I SEMESTER I"
  },
  "ucsphygs25": {
    "pgmName": "FYUGP BSc Physics",
    "code": "UCSPHYGS25",
    "workflowId": "134",
    "name": "Bachelor of  Science in Physics(with Credits)-Regular-FYUGP-2025-Physics-BSc Year I SEMESTER I"
  },
  "fyugpbsczoology": {
    "pgmName": "FYUGP BSc Zoology",
    "code": "UCSZLYGS25",
    "workflowId": "129",
    "name": "Bachelor of Science in Zoology(with Credits)-Regular-FYUGP-2025-Zoology-BSc Year I SEMESTER I"
  },
  "fyugp bsc zoology": {
    "pgmName": "FYUGP BSc Zoology",
    "code": "UCSZLYGS25",
    "workflowId": "129",
    "name": "Bachelor of Science in Zoology(with Credits)-Regular-FYUGP-2025-Zoology-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinzoologywithcreditsregularfyugp2025zoologybscyearisemesteri": {
    "pgmName": "FYUGP BSc Zoology",
    "code": "UCSZLYGS25",
    "workflowId": "129",
    "name": "Bachelor of Science in Zoology(with Credits)-Regular-FYUGP-2025-Zoology-BSc Year I SEMESTER I"
  },
  "bachelor of science in zoology(with credits)-regular-fyugp-2025-zoology-bsc year i semester i": {
    "pgmName": "FYUGP BSc Zoology",
    "code": "UCSZLYGS25",
    "workflowId": "129",
    "name": "Bachelor of Science in Zoology(with Credits)-Regular-FYUGP-2025-Zoology-BSc Year I SEMESTER I"
  },
  "ucszlygs25": {
    "pgmName": "FYUGP BSc Zoology",
    "code": "UCSZLYGS25",
    "workflowId": "129",
    "name": "Bachelor of Science in Zoology(with Credits)-Regular-FYUGP-2025-Zoology-BSc Year I SEMESTER I"
  },
  "fyugpbafunctionalenglish": {
    "pgmName": "FYUGP BA Functional English",
    "code": "UCAFENGS25",
    "workflowId": "78",
    "name": "Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2025-Functional English-BA Year I SEMESTER I"
  },
  "fyugp ba functional english": {
    "pgmName": "FYUGP BA Functional English",
    "code": "UCAFENGS25",
    "workflowId": "78",
    "name": "Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2025-Functional English-BA Year I SEMESTER I"
  },
  "bachelorofartsinfunctionalenglishwithcreditsregularfyugp2025functionalenglishbayearisemesteri": {
    "pgmName": "FYUGP BA Functional English",
    "code": "UCAFENGS25",
    "workflowId": "78",
    "name": "Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2025-Functional English-BA Year I SEMESTER I"
  },
  "bachelor of arts in functional english(with credits)-regular-fyugp-2025-functional english-ba year i semester i": {
    "pgmName": "FYUGP BA Functional English",
    "code": "UCAFENGS25",
    "workflowId": "78",
    "name": "Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2025-Functional English-BA Year I SEMESTER I"
  },
  "ucafengs25": {
    "pgmName": "FYUGP BA Functional English",
    "code": "UCAFENGS25",
    "workflowId": "78",
    "name": "Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2025-Functional English-BA Year I SEMESTER I"
  },
  "fyugpbamalayalam": {
    "pgmName": "FYUGP BA Malayalam",
    "code": "UCAMALGS25",
    "workflowId": "83",
    "name": "Bachelor of Arts in Malayalam(with Credits)-Regular-FYUGP-2025-Malayalam-BA Year I SEMESTER I"
  },
  "fyugp ba malayalam": {
    "pgmName": "FYUGP BA Malayalam",
    "code": "UCAMALGS25",
    "workflowId": "83",
    "name": "Bachelor of Arts in Malayalam(with Credits)-Regular-FYUGP-2025-Malayalam-BA Year I SEMESTER I"
  },
  "bachelorofartsinmalayalamwithcreditsregularfyugp2025malayalambayearisemesteri": {
    "pgmName": "FYUGP BA Malayalam",
    "code": "UCAMALGS25",
    "workflowId": "83",
    "name": "Bachelor of Arts in Malayalam(with Credits)-Regular-FYUGP-2025-Malayalam-BA Year I SEMESTER I"
  },
  "bachelor of arts in malayalam(with credits)-regular-fyugp-2025-malayalam-ba year i semester i": {
    "pgmName": "FYUGP BA Malayalam",
    "code": "UCAMALGS25",
    "workflowId": "83",
    "name": "Bachelor of Arts in Malayalam(with Credits)-Regular-FYUGP-2025-Malayalam-BA Year I SEMESTER I"
  },
  "ucamalgs25": {
    "pgmName": "FYUGP BA Malayalam",
    "code": "UCAMALGS25",
    "workflowId": "83",
    "name": "Bachelor of Arts in Malayalam(with Credits)-Regular-FYUGP-2025-Malayalam-BA Year I SEMESTER I"
  },
  "fyugpbaeconomicsmathematicaleconomics": {
    "pgmName": "FYUGP BA Economics(Mathematical Economics))",
    "code": "UCAECOGS25",
    "workflowId": "76",
    "name": "Bachelor of Arts in Economics(with Credits)-Regular-FYUGP-2025-Economics-BA Year I SEMESTER I"
  },
  "fyugp ba economics(mathematical economics))": {
    "pgmName": "FYUGP BA Economics(Mathematical Economics))",
    "code": "UCAECOGS25",
    "workflowId": "76",
    "name": "Bachelor of Arts in Economics(with Credits)-Regular-FYUGP-2025-Economics-BA Year I SEMESTER I"
  },
  "fyugpbahindi": {
    "pgmName": "FYUGP BA Hindi",
    "code": "UCAHINGS25",
    "workflowId": "80",
    "name": "Bachelor of Arts in Hindi(with Credits)-Regular-FYUGP-2025-Hindi-BA Year I SEMESTER I"
  },
  "fyugp ba hindi": {
    "pgmName": "FYUGP BA Hindi",
    "code": "UCAHINGS25",
    "workflowId": "80",
    "name": "Bachelor of Arts in Hindi(with Credits)-Regular-FYUGP-2025-Hindi-BA Year I SEMESTER I"
  },
  "bachelorofartsinhindiwithcreditsregularfyugp2025hindibayearisemesteri": {
    "pgmName": "FYUGP BA Hindi",
    "code": "UCAHINGS25",
    "workflowId": "80",
    "name": "Bachelor of Arts in Hindi(with Credits)-Regular-FYUGP-2025-Hindi-BA Year I SEMESTER I"
  },
  "bachelor of arts in hindi(with credits)-regular-fyugp-2025-hindi-ba year i semester i": {
    "pgmName": "FYUGP BA Hindi",
    "code": "UCAHINGS25",
    "workflowId": "80",
    "name": "Bachelor of Arts in Hindi(with Credits)-Regular-FYUGP-2025-Hindi-BA Year I SEMESTER I"
  },
  "ucahings25": {
    "pgmName": "FYUGP BA Hindi",
    "code": "UCAHINGS25",
    "workflowId": "80",
    "name": "Bachelor of Arts in Hindi(with Credits)-Regular-FYUGP-2025-Hindi-BA Year I SEMESTER I"
  },
  "fyugpbaurduandislamichistory": {
    "pgmName": "FYUGP BA Urdu and Islamic History",
    "code": "UCAURDISHGS25",
    "workflowId": "89",
    "name": "Bachelor of Arts in Urdu and Islamic History(with Credits)-Regular-FYUGP-2025-Urdu and Islamic History-BA Year I SEMESTER I"
  },
  "fyugp ba urdu and islamic history": {
    "pgmName": "FYUGP BA Urdu and Islamic History",
    "code": "UCAURDISHGS25",
    "workflowId": "89",
    "name": "Bachelor of Arts in Urdu and Islamic History(with Credits)-Regular-FYUGP-2025-Urdu and Islamic History-BA Year I SEMESTER I"
  },
  "bachelorofartsinurduandislamichistorywithcreditsregularfyugp2025urduandislamichistorybayearisemesteri": {
    "pgmName": "FYUGP BA Urdu and Islamic History",
    "code": "UCAURDISHGS25",
    "workflowId": "89",
    "name": "Bachelor of Arts in Urdu and Islamic History(with Credits)-Regular-FYUGP-2025-Urdu and Islamic History-BA Year I SEMESTER I"
  },
  "bachelor of arts in urdu and islamic history(with credits)-regular-fyugp-2025-urdu and islamic history-ba year i semester i": {
    "pgmName": "FYUGP BA Urdu and Islamic History",
    "code": "UCAURDISHGS25",
    "workflowId": "89",
    "name": "Bachelor of Arts in Urdu and Islamic History(with Credits)-Regular-FYUGP-2025-Urdu and Islamic History-BA Year I SEMESTER I"
  },
  "ucaurdishgs25": {
    "pgmName": "FYUGP BA Urdu and Islamic History",
    "code": "UCAURDISHGS25",
    "workflowId": "89",
    "name": "Bachelor of Arts in Urdu and Islamic History(with Credits)-Regular-FYUGP-2025-Urdu and Islamic History-BA Year I SEMESTER I"
  },
  "fyugpbapoliticalscience": {
    "pgmName": "FYUGP BA Political Science",
    "code": "UCAPOSGS25",
    "workflowId": "85",
    "name": "Bachelor of Arts in Political Science(with Credits)-Regular-FYUGP-2025-Political Science-BA SEMESTER I"
  },
  "fyugp ba political science": {
    "pgmName": "FYUGP BA Political Science",
    "code": "UCAPOSGS25",
    "workflowId": "85",
    "name": "Bachelor of Arts in Political Science(with Credits)-Regular-FYUGP-2025-Political Science-BA SEMESTER I"
  },
  "bachelorofartsinpoliticalsciencewithcreditsregularfyugp2025politicalsciencebasemesteri": {
    "pgmName": "FYUGP BA Political Science",
    "code": "UCAPOSGS25",
    "workflowId": "85",
    "name": "Bachelor of Arts in Political Science(with Credits)-Regular-FYUGP-2025-Political Science-BA SEMESTER I"
  },
  "bachelor of arts in political science(with credits)-regular-fyugp-2025-political science-ba semester i": {
    "pgmName": "FYUGP BA Political Science",
    "code": "UCAPOSGS25",
    "workflowId": "85",
    "name": "Bachelor of Arts in Political Science(with Credits)-Regular-FYUGP-2025-Political Science-BA SEMESTER I"
  },
  "ucaposgs25": {
    "pgmName": "FYUGP BA Political Science",
    "code": "UCAPOSGS25",
    "workflowId": "85",
    "name": "Bachelor of Arts in Political Science(with Credits)-Regular-FYUGP-2025-Political Science-BA SEMESTER I"
  },
  "fyugpbasanskrit": {
    "pgmName": "FYUGP BA Sanskrit",
    "code": "UCASANGS25",
    "workflowId": "86",
    "name": "Bachelor of Arts in Sanskrit(with Credits)-Regular-FYUGP-2025-Sanskrit-BA Year I SEMESTER I"
  },
  "fyugp ba sanskrit": {
    "pgmName": "FYUGP BA Sanskrit",
    "code": "UCASANGS25",
    "workflowId": "86",
    "name": "Bachelor of Arts in Sanskrit(with Credits)-Regular-FYUGP-2025-Sanskrit-BA Year I SEMESTER I"
  },
  "bachelorofartsinsanskritwithcreditsregularfyugp2025sanskritbayearisemesteri": {
    "pgmName": "FYUGP BA Sanskrit",
    "code": "UCASANGS25",
    "workflowId": "86",
    "name": "Bachelor of Arts in Sanskrit(with Credits)-Regular-FYUGP-2025-Sanskrit-BA Year I SEMESTER I"
  },
  "bachelor of arts in sanskrit(with credits)-regular-fyugp-2025-sanskrit-ba year i semester i": {
    "pgmName": "FYUGP BA Sanskrit",
    "code": "UCASANGS25",
    "workflowId": "86",
    "name": "Bachelor of Arts in Sanskrit(with Credits)-Regular-FYUGP-2025-Sanskrit-BA Year I SEMESTER I"
  },
  "ucasangs25": {
    "pgmName": "FYUGP BA Sanskrit",
    "code": "UCASANGS25",
    "workflowId": "86",
    "name": "Bachelor of Arts in Sanskrit(with Credits)-Regular-FYUGP-2025-Sanskrit-BA Year I SEMESTER I"
  },
  "fyugpbscstatistics": {
    "pgmName": "FYUGP BSc Statistics",
    "code": "UCSSTAGS25",
    "workflowId": "128",
    "name": "Bachelor of Science in Statistics(with Credits)-Regular-FYUGP-2025-Statistics-BSc Year I SEMESTER I"
  },
  "fyugp bsc statistics": {
    "pgmName": "FYUGP BSc Statistics",
    "code": "UCSSTAGS25",
    "workflowId": "128",
    "name": "Bachelor of Science in Statistics(with Credits)-Regular-FYUGP-2025-Statistics-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinstatisticswithcreditsregularfyugp2025statisticsbscyearisemesteri": {
    "pgmName": "FYUGP BSc Statistics",
    "code": "UCSSTAGS25",
    "workflowId": "128",
    "name": "Bachelor of Science in Statistics(with Credits)-Regular-FYUGP-2025-Statistics-BSc Year I SEMESTER I"
  },
  "bachelor of science in statistics(with credits)-regular-fyugp-2025-statistics-bsc year i semester i": {
    "pgmName": "FYUGP BSc Statistics",
    "code": "UCSSTAGS25",
    "workflowId": "128",
    "name": "Bachelor of Science in Statistics(with Credits)-Regular-FYUGP-2025-Statistics-BSc Year I SEMESTER I"
  },
  "ucsstags25": {
    "pgmName": "FYUGP BSc Statistics",
    "code": "UCSSTAGS25",
    "workflowId": "128",
    "name": "Bachelor of Science in Statistics(with Credits)-Regular-FYUGP-2025-Statistics-BSc Year I SEMESTER I"
  },
  "fyugpbbabusinessadministration": {
    "pgmName": "FYUGP BBA Business Administration",
    "code": "UCCAAMGS25",
    "workflowId": "95",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  "fyugp bba business administration": {
    "pgmName": "FYUGP BBA Business Administration",
    "code": "UCCAAMGS25",
    "workflowId": "95",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  "bachelorofbusinessadministrationwithcreditsregularfyugp2025businessadministrationbbayearisemesteri": {
    "pgmName": "FYUGP BBA Business Administration(Un-Aided)",
    "code": "UCCAAMGS25",
    "workflowId": "95",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  "bachelor of business administration(with credits)-regular-fyugp-2025-business administration-bba year i semester i": {
    "pgmName": "FYUGP BBA Business Administration(Un-Aided)",
    "code": "UCCAAMGS25",
    "workflowId": "95",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  "uccaamgs25": {
    "pgmName": "FYUGP BBA Aviation & Airport Management",
    "code": "UCCAAMGS25",
    "workflowId": "92",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation and Airport Management-BBA Year I SEMESTER I"
  },
  "fyugpbsccomputationalmathematics": {
    "pgmName": "FYUGP BSc Computational Mathematics",
    "code": "UCSCLMGS25",
    "workflowId": "109",
    "name": "Bachelor of Science in Computational Mathematics(with Credits)-Regular-FYUGP-2025-Computational Mathematics-BSc Year I SEMESTER I"
  },
  "fyugp bsc computational mathematics": {
    "pgmName": "FYUGP BSc Computational Mathematics",
    "code": "UCSCLMGS25",
    "workflowId": "109",
    "name": "Bachelor of Science in Computational Mathematics(with Credits)-Regular-FYUGP-2025-Computational Mathematics-BSc Year I SEMESTER I"
  },
  "bachelorofscienceincomputationalmathematicswithcreditsregularfyugp2025computationalmathematicsbscyearisemesteri": {
    "pgmName": "FYUGP BSc Computational Mathematics",
    "code": "UCSCLMGS25",
    "workflowId": "109",
    "name": "Bachelor of Science in Computational Mathematics(with Credits)-Regular-FYUGP-2025-Computational Mathematics-BSc Year I SEMESTER I"
  },
  "bachelor of science in computational mathematics(with credits)-regular-fyugp-2025-computational mathematics-bsc year i semester i": {
    "pgmName": "FYUGP BSc Computational Mathematics",
    "code": "UCSCLMGS25",
    "workflowId": "109",
    "name": "Bachelor of Science in Computational Mathematics(with Credits)-Regular-FYUGP-2025-Computational Mathematics-BSc Year I SEMESTER I"
  },
  "ucsclmgs25": {
    "pgmName": "FYUGP BSc Computational Mathematics",
    "code": "UCSCLMGS25",
    "workflowId": "109",
    "name": "Bachelor of Science in Computational Mathematics(with Credits)-Regular-FYUGP-2025-Computational Mathematics-BSc Year I SEMESTER I"
  },
  "fyugpbaarabicandislamichistory": {
    "pgmName": "FYUGP BA Arabic and Islamic History",
    "code": "UCAARBISHGS25",
    "workflowId": "71",
    "name": "Bachelor of Arts in Arabic and Islamic History(with Credits)-Regular-FYUGP-2025-Arabic and Islamic History-BA Year I SEMESTER I"
  },
  "fyugp ba arabic and islamic history": {
    "pgmName": "FYUGP BA Arabic and Islamic History",
    "code": "UCAARBISHGS25",
    "workflowId": "71",
    "name": "Bachelor of Arts in Arabic and Islamic History(with Credits)-Regular-FYUGP-2025-Arabic and Islamic History-BA Year I SEMESTER I"
  },
  "bachelorofartsinarabicandislamichistorywithcreditsregularfyugp2025arabicandislamichistorybayearisemesteri": {
    "pgmName": "FYUGP BA Arabic and Islamic History",
    "code": "UCAARBISHGS25",
    "workflowId": "71",
    "name": "Bachelor of Arts in Arabic and Islamic History(with Credits)-Regular-FYUGP-2025-Arabic and Islamic History-BA Year I SEMESTER I"
  },
  "bachelor of arts in arabic and islamic history(with credits)-regular-fyugp-2025-arabic and islamic history-ba year i semester i": {
    "pgmName": "FYUGP BA Arabic and Islamic History",
    "code": "UCAARBISHGS25",
    "workflowId": "71",
    "name": "Bachelor of Arts in Arabic and Islamic History(with Credits)-Regular-FYUGP-2025-Arabic and Islamic History-BA Year I SEMESTER I"
  },
  "ucaarbishgs25": {
    "pgmName": "FYUGP BA Arabic and Islamic History",
    "code": "UCAARBISHGS25",
    "workflowId": "71",
    "name": "Bachelor of Arts in Arabic and Islamic History(with Credits)-Regular-FYUGP-2025-Arabic and Islamic History-BA Year I SEMESTER I"
  },
  "fyugpbcacomputerapplications": {
    "pgmName": "FYUGP BCA Computer Applications",
    "code": "UCSBCAGS25",
    "workflowId": "104",
    "name": "Bachelor of Computer Application(with Credits)-Regular-FYUGP-2025-Computer Application-BCA Year I SEMESTER I"
  },
  "fyugp bca computer applications": {
    "pgmName": "FYUGP BCA Computer Applications",
    "code": "UCSBCAGS25",
    "workflowId": "104",
    "name": "Bachelor of Computer Application(with Credits)-Regular-FYUGP-2025-Computer Application-BCA Year I SEMESTER I"
  },
  "bachelorofcomputerapplicationwithcreditsregularfyugp2025computerapplicationbcayearisemesteri": {
    "pgmName": "FYUGP BCA Computer Applications",
    "code": "UCSBCAGS25",
    "workflowId": "104",
    "name": "Bachelor of Computer Application(with Credits)-Regular-FYUGP-2025-Computer Application-BCA Year I SEMESTER I"
  },
  "bachelor of computer application(with credits)-regular-fyugp-2025-computer application-bca year i semester i": {
    "pgmName": "FYUGP BCA Computer Applications",
    "code": "UCSBCAGS25",
    "workflowId": "104",
    "name": "Bachelor of Computer Application(with Credits)-Regular-FYUGP-2025-Computer Application-BCA Year I SEMESTER I"
  },
  "ucsbcags25": {
    "pgmName": "FYUGP BCA Computer Applications",
    "code": "UCSBCAGS25",
    "workflowId": "104",
    "name": "Bachelor of Computer Application(with Credits)-Regular-FYUGP-2025-Computer Application-BCA Year I SEMESTER I"
  },
  "fyugpbadevelopmenteconomics": {
    "pgmName": "FYUGP BA Development Economics",
    "code": "UCADECGS25",
    "workflowId": "75",
    "name": "Bachelor of Arts in Development Economics(with Credits)-Regular-FYUGP-2025-Development Economics-BA Year I SEMESTER I"
  },
  "fyugp ba development economics": {
    "pgmName": "FYUGP BA Development Economics",
    "code": "UCADECGS25",
    "workflowId": "75",
    "name": "Bachelor of Arts in Development Economics(with Credits)-Regular-FYUGP-2025-Development Economics-BA Year I SEMESTER I"
  },
  "bachelorofartsindevelopmenteconomicswithcreditsregularfyugp2025developmenteconomicsbayearisemesteri": {
    "pgmName": "FYUGP BA Development Economics",
    "code": "UCADECGS25",
    "workflowId": "75",
    "name": "Bachelor of Arts in Development Economics(with Credits)-Regular-FYUGP-2025-Development Economics-BA Year I SEMESTER I"
  },
  "bachelor of arts in development economics(with credits)-regular-fyugp-2025-development economics-ba year i semester i": {
    "pgmName": "FYUGP BA Development Economics",
    "code": "UCADECGS25",
    "workflowId": "75",
    "name": "Bachelor of Arts in Development Economics(with Credits)-Regular-FYUGP-2025-Development Economics-BA Year I SEMESTER I"
  },
  "ucadecgs25": {
    "pgmName": "FYUGP BA Development Economics",
    "code": "UCADECGS25",
    "workflowId": "75",
    "name": "Bachelor of Arts in Development Economics(with Credits)-Regular-FYUGP-2025-Development Economics-BA Year I SEMESTER I"
  },
  "fyugpbsclifescienceszoologycomputationalbiology": {
    "pgmName": "FYUGP BSc Life Sciences(Zoology) & Computational Biology",
    "code": "UCSZCBGS25",
    "workflowId": "121",
    "name": "Bachelor of Science in Life Sciences (Zoology ) & Computational Biology(with Credits)-Regular-FYUGP-2025-Life Sciences(Zoology) & Computational Biology-BSC Year I SEMESTER I"
  },
  "fyugp bsc life sciences(zoology) & computational biology": {
    "pgmName": "FYUGP BSc Life Sciences(Zoology) & Computational Biology",
    "code": "UCSZCBGS25",
    "workflowId": "121",
    "name": "Bachelor of Science in Life Sciences (Zoology ) & Computational Biology(with Credits)-Regular-FYUGP-2025-Life Sciences(Zoology) & Computational Biology-BSC Year I SEMESTER I"
  },
  "bachelorofscienceinlifescienceszoologycomputationalbiologywithcreditsregularfyugp2025lifescienceszoologycomputationalbiologybscyearisemesteri": {
    "pgmName": "FYUGP BSc Life Sciences(Zoology) & Computational Biology",
    "code": "UCSZCBGS25",
    "workflowId": "121",
    "name": "Bachelor of Science in Life Sciences (Zoology ) & Computational Biology(with Credits)-Regular-FYUGP-2025-Life Sciences(Zoology) & Computational Biology-BSC Year I SEMESTER I"
  },
  "bachelor of science in life sciences (zoology ) & computational biology(with credits)-regular-fyugp-2025-life sciences(zoology) & computational biology-bsc year i semester i": {
    "pgmName": "FYUGP BSc Life Sciences(Zoology) & Computational Biology",
    "code": "UCSZCBGS25",
    "workflowId": "121",
    "name": "Bachelor of Science in Life Sciences (Zoology ) & Computational Biology(with Credits)-Regular-FYUGP-2025-Life Sciences(Zoology) & Computational Biology-BSC Year I SEMESTER I"
  },
  "ucszcbgs25": {
    "pgmName": "FYUGP BSc Life Sciences(Zoology) & Computational Biology",
    "code": "UCSZCBGS25",
    "workflowId": "121",
    "name": "Bachelor of Science in Life Sciences (Zoology ) & Computational Biology(with Credits)-Regular-FYUGP-2025-Life Sciences(Zoology) & Computational Biology-BSC Year I SEMESTER I"
  },
  "fyugpbscbotany": {
    "pgmName": "FYUGP BSc Botany",
    "code": "UCSBOTGS25",
    "workflowId": "108",
    "name": "Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2025-Botany-BSc Year I SEMESTER I"
  },
  "fyugp bsc botany": {
    "pgmName": "FYUGP BSc Botany",
    "code": "UCSBOTGS25",
    "workflowId": "108",
    "name": "Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2025-Botany-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinbotanywithcreditsregularfyugp2025botanybscyearisemesteri": {
    "pgmName": "FYUGP BSc Botany",
    "code": "UCSBOTGS25",
    "workflowId": "108",
    "name": "Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2025-Botany-BSc Year I SEMESTER I"
  },
  "bachelor of science in botany(with credits)-regular-fyugp-2025-botany-bsc year i semester i": {
    "pgmName": "FYUGP BSc Botany",
    "code": "UCSBOTGS25",
    "workflowId": "108",
    "name": "Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2025-Botany-BSc Year I SEMESTER I"
  },
  "ucsbotgs25": {
    "pgmName": "FYUGP BSc Botany",
    "code": "UCSBOTGS25",
    "workflowId": "108",
    "name": "Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2025-Botany-BSc Year I SEMESTER I"
  },
  "fyugpbcomfinance": {
    "pgmName": "FYUGP BCom Finance",
    "code": "UCCCFNGS25",
    "workflowId": "100",
    "name": "Bachelor of Commerce(Finance)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugp bcom finance": {
    "pgmName": "FYUGP BCom Finance",
    "code": "UCCCFNGS25",
    "workflowId": "100",
    "name": "Bachelor of Commerce(Finance)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelorofcommercefinancewithcreditsregularfyugp2025commercebcomyearisemesteri": {
    "pgmName": "FYUGP BCom Finance",
    "code": "UCCCFNGS25",
    "workflowId": "100",
    "name": "Bachelor of Commerce(Finance)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelor of commerce(finance)(with credits)-regular-fyugp-2025-commerce-bcom year i semester i": {
    "pgmName": "FYUGP BCom Finance",
    "code": "UCCCFNGS25",
    "workflowId": "100",
    "name": "Bachelor of Commerce(Finance)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "ucccfngs25": {
    "pgmName": "FYUGP BCom Finance",
    "code": "UCCCFNGS25",
    "workflowId": "100",
    "name": "Bachelor of Commerce(Finance)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugpbscmicrobiology": {
    "pgmName": "FYUGP BSc Microbiology",
    "code": "UCSMBGGS25",
    "workflowId": "123",
    "name": "Bachelor of Science in Microbiology(with Credits)-Regular-FYUGP-2025-Microbiology-BSc Year I SEMESTER I"
  },
  "fyugp bsc microbiology": {
    "pgmName": "FYUGP BSc Microbiology",
    "code": "UCSMBGGS25",
    "workflowId": "123",
    "name": "Bachelor of Science in Microbiology(with Credits)-Regular-FYUGP-2025-Microbiology-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinmicrobiologywithcreditsregularfyugp2025microbiologybscyearisemesteri": {
    "pgmName": "FYUGP BSc Microbiology",
    "code": "UCSMBGGS25",
    "workflowId": "123",
    "name": "Bachelor of Science in Microbiology(with Credits)-Regular-FYUGP-2025-Microbiology-BSc Year I SEMESTER I"
  },
  "bachelor of science in microbiology(with credits)-regular-fyugp-2025-microbiology-bsc year i semester i": {
    "pgmName": "FYUGP BSc Microbiology",
    "code": "UCSMBGGS25",
    "workflowId": "123",
    "name": "Bachelor of Science in Microbiology(with Credits)-Regular-FYUGP-2025-Microbiology-BSc Year I SEMESTER I"
  },
  "ucsmbggs25": {
    "pgmName": "FYUGP BSc Microbiology",
    "code": "UCSMBGGS25",
    "workflowId": "123",
    "name": "Bachelor of Science in Microbiology(with Credits)-Regular-FYUGP-2025-Microbiology-BSc Year I SEMESTER I"
  },
  "fyugpbscpolymerchemistry": {
    "pgmName": "FYUGP BSc Polymer Chemistry",
    "code": "UCSPLCGS25",
    "workflowId": "125",
    "name": "Bachelor of Science in Polymer Chemistry(with Credits)-Regular-FYUGP-2025-Polymer Chemistry-BSc Year I SEMESTER I"
  },
  "fyugp bsc polymer chemistry": {
    "pgmName": "FYUGP BSc Polymer Chemistry",
    "code": "UCSPLCGS25",
    "workflowId": "125",
    "name": "Bachelor of Science in Polymer Chemistry(with Credits)-Regular-FYUGP-2025-Polymer Chemistry-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinpolymerchemistrywithcreditsregularfyugp2025polymerchemistrybscyearisemesteri": {
    "pgmName": "FYUGP BSc Polymer Chemistry",
    "code": "UCSPLCGS25",
    "workflowId": "125",
    "name": "Bachelor of Science in Polymer Chemistry(with Credits)-Regular-FYUGP-2025-Polymer Chemistry-BSc Year I SEMESTER I"
  },
  "bachelor of science in polymer chemistry(with credits)-regular-fyugp-2025-polymer chemistry-bsc year i semester i": {
    "pgmName": "FYUGP BSc Polymer Chemistry",
    "code": "UCSPLCGS25",
    "workflowId": "125",
    "name": "Bachelor of Science in Polymer Chemistry(with Credits)-Regular-FYUGP-2025-Polymer Chemistry-BSc Year I SEMESTER I"
  },
  "ucsplcgs25": {
    "pgmName": "FYUGP BSc Polymer Chemistry",
    "code": "UCSPLCGS25",
    "workflowId": "125",
    "name": "Bachelor of Science in Polymer Chemistry(with Credits)-Regular-FYUGP-2025-Polymer Chemistry-BSc Year I SEMESTER I"
  },
  "fyugpbbabusinessadministrationunaided": {
    "pgmName": "FYUGP BBA Business Administration(Un-Aided)",
    "code": "UCCAAMGS25",
    "workflowId": "95",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  "fyugp bba business administration(un-aided)": {
    "pgmName": "FYUGP BBA Business Administration(Un-Aided)",
    "code": "UCCAAMGS25",
    "workflowId": "95",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  "fyugpbcomwithcomputerapplication": {
    "pgmName": "FYUGP BCom with Computer Application",
    "code": "UCCCOMCAGS25",
    "workflowId": "97",
    "name": "Bachelor of Commerce(Computer Application)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugp bcom with computer application": {
    "pgmName": "FYUGP BCom with Computer Application",
    "code": "UCCCOMCAGS25",
    "workflowId": "97",
    "name": "Bachelor of Commerce(Computer Application)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelorofcommercecomputerapplicationwithcreditsregularfyugp2025commercebcomyearisemesteri": {
    "pgmName": "FYUGP BCom with Computer Application",
    "code": "UCCCOMCAGS25",
    "workflowId": "97",
    "name": "Bachelor of Commerce(Computer Application)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelor of commerce(computer application)(with credits)-regular-fyugp-2025-commerce-bcom year i semester i": {
    "pgmName": "FYUGP BCom with Computer Application",
    "code": "UCCCOMCAGS25",
    "workflowId": "97",
    "name": "Bachelor of Commerce(Computer Application)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "ucccomcags25": {
    "pgmName": "FYUGP BCom with Computer Application",
    "code": "UCCCOMCAGS25",
    "workflowId": "97",
    "name": "Bachelor of Commerce(Computer Application)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugpbasocialscienceseconomics": {
    "pgmName": "FYUGP BA Social Sciences - Economics",
    "code": "UCASSEGS25",
    "workflowId": "88",
    "name": "Bachelor of Arts in Social Science-Economics(with Credits)-Regular-FYUGP-2025-Social Science-Economics-BA Year I SEMESTER I"
  },
  "fyugp ba social sciences - economics": {
    "pgmName": "FYUGP BA Social Sciences - Economics",
    "code": "UCASSEGS25",
    "workflowId": "88",
    "name": "Bachelor of Arts in Social Science-Economics(with Credits)-Regular-FYUGP-2025-Social Science-Economics-BA Year I SEMESTER I"
  },
  "bachelorofartsinsocialscienceeconomicswithcreditsregularfyugp2025socialscienceeconomicsbayearisemesteri": {
    "pgmName": "FYUGP BA Social Sciences - Economics",
    "code": "UCASSEGS25",
    "workflowId": "88",
    "name": "Bachelor of Arts in Social Science-Economics(with Credits)-Regular-FYUGP-2025-Social Science-Economics-BA Year I SEMESTER I"
  },
  "bachelor of arts in social science-economics(with credits)-regular-fyugp-2025-social science-economics-ba year i semester i": {
    "pgmName": "FYUGP BA Social Sciences - Economics",
    "code": "UCASSEGS25",
    "workflowId": "88",
    "name": "Bachelor of Arts in Social Science-Economics(with Credits)-Regular-FYUGP-2025-Social Science-Economics-BA Year I SEMESTER I"
  },
  "ucassegs25": {
    "pgmName": "FYUGP BA Social Sciences - Economics",
    "code": "UCASSEGS25",
    "workflowId": "88",
    "name": "Bachelor of Arts in Social Science-Economics(with Credits)-Regular-FYUGP-2025-Social Science-Economics-BA Year I SEMESTER I"
  },
  "fyugpbbattm": {
    "pgmName": "FYUGP BBA TTM",
    "code": "UCCAAMGS25",
    "workflowId": "94",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA-TTM-BBA Year I SEMESTER I"
  },
  "fyugp bba ttm": {
    "pgmName": "FYUGP BBA TTM",
    "code": "UCCAAMGS25",
    "workflowId": "94",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA-TTM-BBA Year I SEMESTER I"
  },
  "bachelorofbusinessadministrationwithcreditsregularfyugp2025bbattmbbayearisemesteri": {
    "pgmName": "FYUGP BBA TTM",
    "code": "UCCAAMGS25",
    "workflowId": "94",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA-TTM-BBA Year I SEMESTER I"
  },
  "bachelor of business administration(with credits)-regular-fyugp-2025-bba-ttm-bba year i semester i": {
    "pgmName": "FYUGP BBA TTM",
    "code": "UCCAAMGS25",
    "workflowId": "94",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA-TTM-BBA Year I SEMESTER I"
  },
  "fyugpbscbiotechnology": {
    "pgmName": "FYUGP BSc Biotechnology",
    "code": "UCSBITGS25",
    "workflowId": "107",
    "name": "Bachelor of Science in Biotechnology(with Credits)-Regular-FYUGP-2025-Biotechnology-BSc Year I SEMESTER I"
  },
  "fyugp bsc biotechnology": {
    "pgmName": "FYUGP BSc Biotechnology",
    "code": "UCSBITGS25",
    "workflowId": "107",
    "name": "Bachelor of Science in Biotechnology(with Credits)-Regular-FYUGP-2025-Biotechnology-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinbiotechnologywithcreditsregularfyugp2025biotechnologybscyearisemesteri": {
    "pgmName": "FYUGP BSc Biotechnology",
    "code": "UCSBITGS25",
    "workflowId": "107",
    "name": "Bachelor of Science in Biotechnology(with Credits)-Regular-FYUGP-2025-Biotechnology-BSc Year I SEMESTER I"
  },
  "bachelor of science in biotechnology(with credits)-regular-fyugp-2025-biotechnology-bsc year i semester i": {
    "pgmName": "FYUGP BSc Biotechnology",
    "code": "UCSBITGS25",
    "workflowId": "107",
    "name": "Bachelor of Science in Biotechnology(with Credits)-Regular-FYUGP-2025-Biotechnology-BSc Year I SEMESTER I"
  },
  "ucsbitgs25": {
    "pgmName": "FYUGP BSc Biotechnology",
    "code": "UCSBITGS25",
    "workflowId": "107",
    "name": "Bachelor of Science in Biotechnology(with Credits)-Regular-FYUGP-2025-Biotechnology-BSc Year I SEMESTER I"
  },
  "fyugpbscpsychology": {
    "pgmName": "FYUGP BSc Psychology",
    "code": "UCSPSYGS25",
    "workflowId": "127",
    "name": "Bachelor of Science in Psychology(with Credits)-Regular-FYUGP-2025-Psychology-BSc Year I SEMESTER I"
  },
  "fyugp bsc psychology": {
    "pgmName": "FYUGP BSc Psychology",
    "code": "UCSPSYGS25",
    "workflowId": "127",
    "name": "Bachelor of Science in Psychology(with Credits)-Regular-FYUGP-2025-Psychology-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinpsychologywithcreditsregularfyugp2025psychologybscyearisemesteri": {
    "pgmName": "FYUGP BSc Psychology",
    "code": "UCSPSYGS25",
    "workflowId": "127",
    "name": "Bachelor of Science in Psychology(with Credits)-Regular-FYUGP-2025-Psychology-BSc Year I SEMESTER I"
  },
  "bachelor of science in psychology(with credits)-regular-fyugp-2025-psychology-bsc year i semester i": {
    "pgmName": "FYUGP BSc Psychology",
    "code": "UCSPSYGS25",
    "workflowId": "127",
    "name": "Bachelor of Science in Psychology(with Credits)-Regular-FYUGP-2025-Psychology-BSc Year I SEMESTER I"
  },
  "ucspsygs25": {
    "pgmName": "FYUGP BSc Psychology",
    "code": "UCSPSYGS25",
    "workflowId": "127",
    "name": "Bachelor of Science in Psychology(with Credits)-Regular-FYUGP-2025-Psychology-BSc Year I SEMESTER I"
  },
  "fyugpbscgeography": {
    "pgmName": "FYUGP BSc Geography",
    "code": "UCSGEGGS25",
    "workflowId": "116",
    "name": "Bachelor of Science in Geography(with Credits)-Regular-FYUGP-2025-Geography-BSc Year I SEMESTER I"
  },
  "fyugp bsc geography": {
    "pgmName": "FYUGP BSc Geography",
    "code": "UCSGEGGS25",
    "workflowId": "116",
    "name": "Bachelor of Science in Geography(with Credits)-Regular-FYUGP-2025-Geography-BSc Year I SEMESTER I"
  },
  "bachelorofscienceingeographywithcreditsregularfyugp2025geographybscyearisemesteri": {
    "pgmName": "FYUGP BSc Geography",
    "code": "UCSGEGGS25",
    "workflowId": "116",
    "name": "Bachelor of Science in Geography(with Credits)-Regular-FYUGP-2025-Geography-BSc Year I SEMESTER I"
  },
  "bachelor of science in geography(with credits)-regular-fyugp-2025-geography-bsc year i semester i": {
    "pgmName": "FYUGP BSc Geography",
    "code": "UCSGEGGS25",
    "workflowId": "116",
    "name": "Bachelor of Science in Geography(with Credits)-Regular-FYUGP-2025-Geography-BSc Year I SEMESTER I"
  },
  "ucsgeggs25": {
    "pgmName": "FYUGP BSc Geography",
    "code": "UCSGEGGS25",
    "workflowId": "116",
    "name": "Bachelor of Science in Geography(with Credits)-Regular-FYUGP-2025-Geography-BSc Year I SEMESTER I"
  },
  "fyugpbswbachelorofsocialwork": {
    "pgmName": "FYUGP BSW Bachelor of Social Work",
    "code": "UCBBSWGS25",
    "workflowId": "130",
    "name": "Bachelor of Social Work(with Credits)-Regular-FYUGP-2025-BSW-BSW Year I SEMESTER I"
  },
  "fyugp bsw bachelor of social work": {
    "pgmName": "FYUGP BSW Bachelor of Social Work",
    "code": "UCBBSWGS25",
    "workflowId": "130",
    "name": "Bachelor of Social Work(with Credits)-Regular-FYUGP-2025-BSW-BSW Year I SEMESTER I"
  },
  "bachelorofsocialworkwithcreditsregularfyugp2025bswbswyearisemesteri": {
    "pgmName": "FYUGP BSW Bachelor of Social Work",
    "code": "UCBBSWGS25",
    "workflowId": "130",
    "name": "Bachelor of Social Work(with Credits)-Regular-FYUGP-2025-BSW-BSW Year I SEMESTER I"
  },
  "bachelor of social work(with credits)-regular-fyugp-2025-bsw-bsw year i semester i": {
    "pgmName": "FYUGP BSW Bachelor of Social Work",
    "code": "UCBBSWGS25",
    "workflowId": "130",
    "name": "Bachelor of Social Work(with Credits)-Regular-FYUGP-2025-BSW-BSW Year I SEMESTER I"
  },
  "ucbbswgs25": {
    "pgmName": "FYUGP BSW Bachelor of Social Work",
    "code": "UCBBSWGS25",
    "workflowId": "130",
    "name": "Bachelor of Social Work(with Credits)-Regular-FYUGP-2025-BSW-BSW Year I SEMESTER I"
  },
  "fyugpbbaaviationandhospitality": {
    "pgmName": "FYUGP BBA Aviation and Hospitality",
    "code": "UCCAVHGS25",
    "workflowId": "91",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation & Hospitality-BBA Year I SEMESTER I"
  },
  "fyugp bba aviation and hospitality": {
    "pgmName": "FYUGP BBA Aviation and Hospitality",
    "code": "UCCAVHGS25",
    "workflowId": "91",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation & Hospitality-BBA Year I SEMESTER I"
  },
  "bachelorofbusinessadministrationwithcreditsregularfyugp2025bbaaviationhospitalitybbayearisemesteri": {
    "pgmName": "FYUGP BBA Aviation and Hospitality",
    "code": "UCCAVHGS25",
    "workflowId": "91",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation & Hospitality-BBA Year I SEMESTER I"
  },
  "bachelor of business administration(with credits)-regular-fyugp-2025-bba aviation & hospitality-bba year i semester i": {
    "pgmName": "FYUGP BBA Aviation and Hospitality",
    "code": "UCCAVHGS25",
    "workflowId": "91",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation & Hospitality-BBA Year I SEMESTER I"
  },
  "uccavhgs25": {
    "pgmName": "FYUGP BBA Aviation and Hospitality",
    "code": "UCCAVHGS25",
    "workflowId": "91",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation & Hospitality-BBA Year I SEMESTER I"
  },
  "fyugpbcomlogistics": {
    "pgmName": "FYUGP BCom Logistics",
    "code": "UCCCLGGS25",
    "workflowId": "101",
    "name": "Bachelor of Commerce(Logistics)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugp bcom logistics": {
    "pgmName": "FYUGP BCom Logistics",
    "code": "UCCCLGGS25",
    "workflowId": "101",
    "name": "Bachelor of Commerce(Logistics)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelorofcommercelogisticswithcreditsregularfyugp2025commercebcomyearisemesteri": {
    "pgmName": "FYUGP BCom Logistics",
    "code": "UCCCLGGS25",
    "workflowId": "101",
    "name": "Bachelor of Commerce(Logistics)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelor of commerce(logistics)(with credits)-regular-fyugp-2025-commerce-bcom year i semester i": {
    "pgmName": "FYUGP BCom Logistics",
    "code": "UCCCLGGS25",
    "workflowId": "101",
    "name": "Bachelor of Commerce(Logistics)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "uccclggs25": {
    "pgmName": "FYUGP BCom Logistics",
    "code": "UCCCLGGS25",
    "workflowId": "101",
    "name": "Bachelor of Commerce(Logistics)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugpbbahospitaladministration": {
    "pgmName": "FYUGP BBA Hospital Administration",
    "code": "UCCAAMGS25",
    "workflowId": "93",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Hospital Administration-BBA Year I SEMESTER I"
  },
  "fyugp bba hospital administration": {
    "pgmName": "FYUGP BBA Hospital Administration",
    "code": "UCCAAMGS25",
    "workflowId": "93",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Hospital Administration-BBA Year I SEMESTER I"
  },
  "bachelorofbusinessadministrationwithcreditsregularfyugp2025bbahospitaladministrationbbayearisemesteri": {
    "pgmName": "FYUGP BBA Hospital Administration",
    "code": "UCCAAMGS25",
    "workflowId": "93",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Hospital Administration-BBA Year I SEMESTER I"
  },
  "bachelor of business administration(with credits)-regular-fyugp-2025-bba hospital administration-bba year i semester i": {
    "pgmName": "FYUGP BBA Hospital Administration",
    "code": "UCCAAMGS25",
    "workflowId": "93",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Hospital Administration-BBA Year I SEMESTER I"
  },
  "fyugpbscbiochemistry": {
    "pgmName": "FYUGP BSc Bio Chemistry",
    "code": "UCSBICGS25",
    "workflowId": "106",
    "name": "Bachelor of Science in Biochemistry(with Credits)-Regular-FYUGP-2025-Biochemistry-BSc Year I SEMESTER I"
  },
  "fyugp bsc bio chemistry": {
    "pgmName": "FYUGP BSc Bio Chemistry",
    "code": "UCSBICGS25",
    "workflowId": "106",
    "name": "Bachelor of Science in Biochemistry(with Credits)-Regular-FYUGP-2025-Biochemistry-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinbiochemistrywithcreditsregularfyugp2025biochemistrybscyearisemesteri": {
    "pgmName": "FYUGP BSc Bio Chemistry",
    "code": "UCSBICGS25",
    "workflowId": "106",
    "name": "Bachelor of Science in Biochemistry(with Credits)-Regular-FYUGP-2025-Biochemistry-BSc Year I SEMESTER I"
  },
  "bachelor of science in biochemistry(with credits)-regular-fyugp-2025-biochemistry-bsc year i semester i": {
    "pgmName": "FYUGP BSc Bio Chemistry",
    "code": "UCSBICGS25",
    "workflowId": "106",
    "name": "Bachelor of Science in Biochemistry(with Credits)-Regular-FYUGP-2025-Biochemistry-BSc Year I SEMESTER I"
  },
  "ucsbicgs25": {
    "pgmName": "FYUGP BSc Bio Chemistry",
    "code": "UCSBICGS25",
    "workflowId": "106",
    "name": "Bachelor of Science in Biochemistry(with Credits)-Regular-FYUGP-2025-Biochemistry-BSc Year I SEMESTER I"
  },
  "fyugpbscfoodtechnology": {
    "pgmName": "FYUGP BSc Food Technology",
    "code": "UCSFTYGS25",
    "workflowId": "114",
    "name": "Bachelor of Science in Food Technology(with Credits)-Regular-FYUGP-2025-Food Technology-BSc Year I SEMESTER I"
  },
  "fyugp bsc food technology": {
    "pgmName": "FYUGP BSc Food Technology",
    "code": "UCSFTYGS25",
    "workflowId": "114",
    "name": "Bachelor of Science in Food Technology(with Credits)-Regular-FYUGP-2025-Food Technology-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinfoodtechnologywithcreditsregularfyugp2025foodtechnologybscyearisemesteri": {
    "pgmName": "FYUGP BSc Food Technology",
    "code": "UCSFTYGS25",
    "workflowId": "114",
    "name": "Bachelor of Science in Food Technology(with Credits)-Regular-FYUGP-2025-Food Technology-BSc Year I SEMESTER I"
  },
  "bachelor of science in food technology(with credits)-regular-fyugp-2025-food technology-bsc year i semester i": {
    "pgmName": "FYUGP BSc Food Technology",
    "code": "UCSFTYGS25",
    "workflowId": "114",
    "name": "Bachelor of Science in Food Technology(with Credits)-Regular-FYUGP-2025-Food Technology-BSc Year I SEMESTER I"
  },
  "ucsftygs25": {
    "pgmName": "FYUGP BSc Food Technology",
    "code": "UCSFTYGS25",
    "workflowId": "114",
    "name": "Bachelor of Science in Food Technology(with Credits)-Regular-FYUGP-2025-Food Technology-BSc Year I SEMESTER I"
  },
  "fyugpbscartificialintelligenceandmachinelearning": {
    "pgmName": "FYUGP BSc  Artificial Intelligence and Machine Learning",
    "code": "UCSAIMLGS25",
    "workflowId": "105",
    "name": "Bachelor of Science in Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Artificial Intelligence and Machine Learning-BSc Year I SEMESTER I"
  },
  "fyugp bsc  artificial intelligence and machine learning": {
    "pgmName": "FYUGP BSc  Artificial Intelligence and Machine Learning",
    "code": "UCSAIMLGS25",
    "workflowId": "105",
    "name": "Bachelor of Science in Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Artificial Intelligence and Machine Learning-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinartificialintelligenceandmachinelearningwithcreditsregularfyugp2025artificialintelligenceandmachinelearningbscyearisemesteri": {
    "pgmName": "FYUGP BSc  Artificial Intelligence and Machine Learning",
    "code": "UCSAIMLGS25",
    "workflowId": "105",
    "name": "Bachelor of Science in Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Artificial Intelligence and Machine Learning-BSc Year I SEMESTER I"
  },
  "bachelor of science in artificial intelligence and machine learning(with credits)-regular-fyugp-2025-artificial intelligence and machine learning-bsc year i semester i": {
    "pgmName": "FYUGP BSc  Artificial Intelligence and Machine Learning",
    "code": "UCSAIMLGS25",
    "workflowId": "105",
    "name": "Bachelor of Science in Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Artificial Intelligence and Machine Learning-BSc Year I SEMESTER I"
  },
  "ucsaimlgs25": {
    "pgmName": "FYUGP BSc  Artificial Intelligence and Machine Learning",
    "code": "UCSAIMLGS25",
    "workflowId": "105",
    "name": "Bachelor of Science in Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Artificial Intelligence and Machine Learning-BSc Year I SEMESTER I"
  },
  "fyugpbsccybersecurity": {
    "pgmName": "FYUGP BSc Cyber Security",
    "code": "UCSCSCYS25",
    "workflowId": "164",
    "name": "Bachelor of Science in Cyber Security(with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "fyugp bsc cyber security": {
    "pgmName": "FYUGP BSc Cyber Security",
    "code": "UCSCSCYS25",
    "workflowId": "164",
    "name": "Bachelor of Science in Cyber Security(with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "bachelorofscienceincybersecuritywithcreditsregularfyugp2025computersciencebscyearisemesteri": {
    "pgmName": "FYUGP BSc Cyber Security",
    "code": "UCSCSCYS25",
    "workflowId": "164",
    "name": "Bachelor of Science in Cyber Security(with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "bachelor of science in cyber security(with credits)-regular-fyugp-2025-computer science-bsc year i semester i": {
    "pgmName": "FYUGP BSc Cyber Security",
    "code": "UCSCSCYS25",
    "workflowId": "164",
    "name": "Bachelor of Science in Cyber Security(with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "ucscscys25": {
    "pgmName": "FYUGP BSc Cyber Security",
    "code": "UCSCSCYS25",
    "workflowId": "164",
    "name": "Bachelor of Science in Cyber Security(with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "fyugpbscdataanalytics": {
    "pgmName": "FYUGP BSc Data Analytics",
    "code": "UCSDATAGS25",
    "workflowId": "165",
    "name": "Bachelor of Science in Data Analytics(with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "fyugp bsc data analytics": {
    "pgmName": "FYUGP BSc Data Analytics",
    "code": "UCSDATAGS25",
    "workflowId": "165",
    "name": "Bachelor of Science in Data Analytics(with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "bachelorofscienceindataanalyticswithcreditsregularfyugp2025computersciencebscyearisemesteri": {
    "pgmName": "FYUGP BSc Data Analytics",
    "code": "UCSDATAGS25",
    "workflowId": "165",
    "name": "Bachelor of Science in Data Analytics(with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "bachelor of science in data analytics(with credits)-regular-fyugp-2025-computer science-bsc year i semester i": {
    "pgmName": "FYUGP BSc Data Analytics",
    "code": "UCSDATAGS25",
    "workflowId": "165",
    "name": "Bachelor of Science in Data Analytics(with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "ucsdatags25": {
    "pgmName": "FYUGP BSc Data Analytics",
    "code": "UCSDATAGS25",
    "workflowId": "165",
    "name": "Bachelor of Science in Data Analytics(with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "fyugpbscmathematicsformachinelearningdatascience": {
    "pgmName": "FYUGP BSC Mathematics for Machine Learning & Data Science",
    "code": "UCCMMDGS26",
    "workflowId": "507",
    "name": "Bachelor of Science in Mathematics for Machine Learning and Data Science(with Credits)-Regular-FYUGP-2026-Mathematics-BSc Year I SEMESTER I"
  },
  "fyugp bsc mathematics for machine learning & data science": {
    "pgmName": "FYUGP BSC Mathematics for Machine Learning & Data Science",
    "code": "UCCMMDGS26",
    "workflowId": "507",
    "name": "Bachelor of Science in Mathematics for Machine Learning and Data Science(with Credits)-Regular-FYUGP-2026-Mathematics-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinmathematicsformachinelearninganddatasciencewithcreditsregularfyugp2026mathematicsbscyearisemesteri": {
    "pgmName": "FYUGP BSC Mathematics for Machine Learning & Data Science",
    "code": "UCCMMDGS26",
    "workflowId": "507",
    "name": "Bachelor of Science in Mathematics for Machine Learning and Data Science(with Credits)-Regular-FYUGP-2026-Mathematics-BSc Year I SEMESTER I"
  },
  "bachelor of science in mathematics for machine learning and data science(with credits)-regular-fyugp-2026-mathematics-bsc year i semester i": {
    "pgmName": "FYUGP BSC Mathematics for Machine Learning & Data Science",
    "code": "UCCMMDGS26",
    "workflowId": "507",
    "name": "Bachelor of Science in Mathematics for Machine Learning and Data Science(with Credits)-Regular-FYUGP-2026-Mathematics-BSc Year I SEMESTER I"
  },
  "uccmmdgs26": {
    "pgmName": "FYUGP BSC Mathematics for Machine Learning & Data Science",
    "code": "UCCMMDGS26",
    "workflowId": "507",
    "name": "Bachelor of Science in Mathematics for Machine Learning and Data Science(with Credits)-Regular-FYUGP-2026-Mathematics-BSc Year I SEMESTER I"
  },
  "fyugpbbalogistics": {
    "pgmName": "FYUGP BBA Logistics",
    "code": "UCCBLOGS25",
    "workflowId": "90",
    "name": "Bachelor of Business Administration - Logistics(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  "fyugp bba logistics": {
    "pgmName": "FYUGP BBA Logistics",
    "code": "UCCBLOGS25",
    "workflowId": "90",
    "name": "Bachelor of Business Administration - Logistics(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  "bachelorofbusinessadministrationlogisticswithcreditsregularfyugp2025businessadministrationbbayearisemesteri": {
    "pgmName": "FYUGP BBA Logistics",
    "code": "UCCBLOGS25",
    "workflowId": "90",
    "name": "Bachelor of Business Administration - Logistics(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  "bachelor of business administration - logistics(with credits)-regular-fyugp-2025-business administration-bba year i semester i": {
    "pgmName": "FYUGP BBA Logistics",
    "code": "UCCBLOGS25",
    "workflowId": "90",
    "name": "Bachelor of Business Administration - Logistics(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  "uccblogs25": {
    "pgmName": "FYUGP BBA Logistics",
    "code": "UCCBLOGS25",
    "workflowId": "90",
    "name": "Bachelor of Business Administration - Logistics(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  "fyugpbscelectronics": {
    "pgmName": "FYUGP BSc Electronics",
    "code": "UCSELEGS25",
    "workflowId": "113",
    "name": "Bachelor of Science in Electronics(with Credits)-Regular-FYUGP-2025-Electronics-BSc Year I SEMESTER I"
  },
  "fyugp bsc electronics": {
    "pgmName": "FYUGP BSc Electronics",
    "code": "UCSELEGS25",
    "workflowId": "113",
    "name": "Bachelor of Science in Electronics(with Credits)-Regular-FYUGP-2025-Electronics-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinelectronicswithcreditsregularfyugp2025electronicsbscyearisemesteri": {
    "pgmName": "FYUGP BSc Electronics",
    "code": "UCSELEGS25",
    "workflowId": "113",
    "name": "Bachelor of Science in Electronics(with Credits)-Regular-FYUGP-2025-Electronics-BSc Year I SEMESTER I"
  },
  "bachelor of science in electronics(with credits)-regular-fyugp-2025-electronics-bsc year i semester i": {
    "pgmName": "FYUGP BSc Electronics",
    "code": "UCSELEGS25",
    "workflowId": "113",
    "name": "Bachelor of Science in Electronics(with Credits)-Regular-FYUGP-2025-Electronics-BSc Year I SEMESTER I"
  },
  "ucselegs25": {
    "pgmName": "FYUGP BSc Electronics",
    "code": "UCSELEGS25",
    "workflowId": "113",
    "name": "Bachelor of Science in Electronics(with Credits)-Regular-FYUGP-2025-Electronics-BSc Year I SEMESTER I"
  },
  "fyugpbaafzalululama": {
    "pgmName": "FYUGP BA Afzal-Ul-Ulama",
    "code": "UCAAFUGS25",
    "workflowId": "70",
    "name": "Bachelor of Arts in Afzal-Ul-Ulama(with Credits)-Regular-FYUGP-2025-Afzal-Ul-Ulama-BA Year I SEMESTER I"
  },
  "fyugp ba afzal-ul-ulama": {
    "pgmName": "FYUGP BA Afzal-Ul-Ulama",
    "code": "UCAAFUGS25",
    "workflowId": "70",
    "name": "Bachelor of Arts in Afzal-Ul-Ulama(with Credits)-Regular-FYUGP-2025-Afzal-Ul-Ulama-BA Year I SEMESTER I"
  },
  "bachelorofartsinafzalululamawithcreditsregularfyugp2025afzalululamabayearisemesteri": {
    "pgmName": "FYUGP BA Afzal-Ul-Ulama",
    "code": "UCAAFUGS25",
    "workflowId": "70",
    "name": "Bachelor of Arts in Afzal-Ul-Ulama(with Credits)-Regular-FYUGP-2025-Afzal-Ul-Ulama-BA Year I SEMESTER I"
  },
  "bachelor of arts in afzal-ul-ulama(with credits)-regular-fyugp-2025-afzal-ul-ulama-ba year i semester i": {
    "pgmName": "FYUGP BA Afzal-Ul-Ulama",
    "code": "UCAAFUGS25",
    "workflowId": "70",
    "name": "Bachelor of Arts in Afzal-Ul-Ulama(with Credits)-Regular-FYUGP-2025-Afzal-Ul-Ulama-BA Year I SEMESTER I"
  },
  "ucaafugs25": {
    "pgmName": "FYUGP BA Afzal-Ul-Ulama",
    "code": "UCAAFUGS25",
    "workflowId": "70",
    "name": "Bachelor of Arts in Afzal-Ul-Ulama(with Credits)-Regular-FYUGP-2025-Afzal-Ul-Ulama-BA Year I SEMESTER I"
  },
  "fyugpbsccostumeandfashiondesigning": {
    "pgmName": "FYUGP BSc Costume and Fashion Designing",
    "code": "UCSCFDGS25",
    "workflowId": "112",
    "name": "Bachelor of Science in Costume and Fashion Designing(with Credits)-Regular-FYUGP-2025-Costume and Fashion Designing-BSc Year I SEMESTER I"
  },
  "fyugp bsc costume and fashion designing": {
    "pgmName": "FYUGP BSc Costume and Fashion Designing",
    "code": "UCSCFDGS25",
    "workflowId": "112",
    "name": "Bachelor of Science in Costume and Fashion Designing(with Credits)-Regular-FYUGP-2025-Costume and Fashion Designing-BSc Year I SEMESTER I"
  },
  "bachelorofscienceincostumeandfashiondesigningwithcreditsregularfyugp2025costumeandfashiondesigningbscyearisemesteri": {
    "pgmName": "FYUGP BSc Costume and Fashion Designing",
    "code": "UCSCFDGS25",
    "workflowId": "112",
    "name": "Bachelor of Science in Costume and Fashion Designing(with Credits)-Regular-FYUGP-2025-Costume and Fashion Designing-BSc Year I SEMESTER I"
  },
  "bachelor of science in costume and fashion designing(with credits)-regular-fyugp-2025-costume and fashion designing-bsc year i semester i": {
    "pgmName": "FYUGP BSc Costume and Fashion Designing",
    "code": "UCSCFDGS25",
    "workflowId": "112",
    "name": "Bachelor of Science in Costume and Fashion Designing(with Credits)-Regular-FYUGP-2025-Costume and Fashion Designing-BSc Year I SEMESTER I"
  },
  "ucscfdgs25": {
    "pgmName": "FYUGP BSc Costume and Fashion Designing",
    "code": "UCSCFDGS25",
    "workflowId": "112",
    "name": "Bachelor of Science in Costume and Fashion Designing(with Credits)-Regular-FYUGP-2025-Costume and Fashion Designing-BSc Year I SEMESTER I"
  },
  "fyugpbschotelmanagementandcateringscience": {
    "pgmName": "FYUGP BSc.Hotel Management and Catering Science",
    "code": "UCSHMCGS25",
    "workflowId": "119",
    "name": "Bachelor of Science in Hotel Management and Catering Science(with Credits)-Regular-FYUGP-2025-Hotel Management and Catering Science-BSc Year I SEMESTER I"
  },
  "fyugp bsc.hotel management and catering science": {
    "pgmName": "FYUGP BSc.Hotel Management and Catering Science",
    "code": "UCSHMCGS25",
    "workflowId": "119",
    "name": "Bachelor of Science in Hotel Management and Catering Science(with Credits)-Regular-FYUGP-2025-Hotel Management and Catering Science-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinhotelmanagementandcateringsciencewithcreditsregularfyugp2025hotelmanagementandcateringsciencebscyearisemesteri": {
    "pgmName": "FYUGP BSc.Hotel Management and Catering Science",
    "code": "UCSHMCGS25",
    "workflowId": "119",
    "name": "Bachelor of Science in Hotel Management and Catering Science(with Credits)-Regular-FYUGP-2025-Hotel Management and Catering Science-BSc Year I SEMESTER I"
  },
  "bachelor of science in hotel management and catering science(with credits)-regular-fyugp-2025-hotel management and catering science-bsc year i semester i": {
    "pgmName": "FYUGP BSc.Hotel Management and Catering Science",
    "code": "UCSHMCGS25",
    "workflowId": "119",
    "name": "Bachelor of Science in Hotel Management and Catering Science(with Credits)-Regular-FYUGP-2025-Hotel Management and Catering Science-BSc Year I SEMESTER I"
  },
  "ucshmcgs25": {
    "pgmName": "FYUGP BSc.Hotel Management and Catering Science",
    "code": "UCSHMCGS25",
    "workflowId": "119",
    "name": "Bachelor of Science in Hotel Management and Catering Science(with Credits)-Regular-FYUGP-2025-Hotel Management and Catering Science-BSc Year I SEMESTER I"
  },
  "fyugpbbaaviationairportmanagement": {
    "pgmName": "FYUGP BBA Aviation & Airport Management",
    "code": "UCCAAMGS25",
    "workflowId": "92",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation and Airport Management-BBA Year I SEMESTER I"
  },
  "fyugp bba aviation & airport management": {
    "pgmName": "FYUGP BBA Aviation & Airport Management",
    "code": "UCCAAMGS25",
    "workflowId": "92",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation and Airport Management-BBA Year I SEMESTER I"
  },
  "bachelorofbusinessadministrationwithcreditsregularfyugp2025bbaaviationandairportmanagementbbayearisemesteri": {
    "pgmName": "FYUGP BBA Aviation & Airport Management",
    "code": "UCCAAMGS25",
    "workflowId": "92",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation and Airport Management-BBA Year I SEMESTER I"
  },
  "bachelor of business administration(with credits)-regular-fyugp-2025-bba aviation and airport management-bba year i semester i": {
    "pgmName": "FYUGP BBA Aviation & Airport Management",
    "code": "UCCAAMGS25",
    "workflowId": "92",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation and Airport Management-BBA Year I SEMESTER I"
  },
  "fyugpbscgeoinformaticsandremotesensing": {
    "pgmName": "FYUGP BSc Geoinformatics and Remote Sensing",
    "code": "UCSGRSGS25",
    "workflowId": "117",
    "name": "Bachelor of Science in Geoinformatics and Remote Sensing(with Credits)-Regular-FYUGP-2025-Geoinformatics and Remote Sensing-BSc Year I SEMESTER I"
  },
  "fyugp bsc geoinformatics and remote sensing": {
    "pgmName": "FYUGP BSc Geoinformatics and Remote Sensing",
    "code": "UCSGRSGS25",
    "workflowId": "117",
    "name": "Bachelor of Science in Geoinformatics and Remote Sensing(with Credits)-Regular-FYUGP-2025-Geoinformatics and Remote Sensing-BSc Year I SEMESTER I"
  },
  "bachelorofscienceingeoinformaticsandremotesensingwithcreditsregularfyugp2025geoinformaticsandremotesensingbscyearisemesteri": {
    "pgmName": "FYUGP BSc Geoinformatics and Remote Sensing",
    "code": "UCSGRSGS25",
    "workflowId": "117",
    "name": "Bachelor of Science in Geoinformatics and Remote Sensing(with Credits)-Regular-FYUGP-2025-Geoinformatics and Remote Sensing-BSc Year I SEMESTER I"
  },
  "bachelor of science in geoinformatics and remote sensing(with credits)-regular-fyugp-2025-geoinformatics and remote sensing-bsc year i semester i": {
    "pgmName": "FYUGP BSc Geoinformatics and Remote Sensing",
    "code": "UCSGRSGS25",
    "workflowId": "117",
    "name": "Bachelor of Science in Geoinformatics and Remote Sensing(with Credits)-Regular-FYUGP-2025-Geoinformatics and Remote Sensing-BSc Year I SEMESTER I"
  },
  "ucsgrsgs25": {
    "pgmName": "FYUGP BSc Geoinformatics and Remote Sensing",
    "code": "UCSGRSGS25",
    "workflowId": "117",
    "name": "Bachelor of Science in Geoinformatics and Remote Sensing(with Credits)-Regular-FYUGP-2025-Geoinformatics and Remote Sensing-BSc Year I SEMESTER I"
  },
  "fyugpbcomfinancewithforensicaccounting": {
    "pgmName": "FYUGP Bcom Finance with Forensic Accounting",
    "code": "UCCCFFAGS25",
    "workflowId": "99",
    "name": "Bachelor of Commerce(Finance With Forensic Accounting)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugp bcom finance with forensic accounting": {
    "pgmName": "FYUGP Bcom Finance with Forensic Accounting",
    "code": "UCCCFFAGS25",
    "workflowId": "99",
    "name": "Bachelor of Commerce(Finance With Forensic Accounting)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelorofcommercefinancewithforensicaccountingwithcreditsregularfyugp2025commercebcomyearisemesteri": {
    "pgmName": "FYUGP Bcom Finance with Forensic Accounting",
    "code": "UCCCFFAGS25",
    "workflowId": "99",
    "name": "Bachelor of Commerce(Finance With Forensic Accounting)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelor of commerce(finance with forensic accounting)(with credits)-regular-fyugp-2025-commerce-bcom year i semester i": {
    "pgmName": "FYUGP Bcom Finance with Forensic Accounting",
    "code": "UCCCFFAGS25",
    "workflowId": "99",
    "name": "Bachelor of Commerce(Finance With Forensic Accounting)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "ucccffags25": {
    "pgmName": "FYUGP Bcom Finance with Forensic Accounting",
    "code": "UCCCFFAGS25",
    "workflowId": "99",
    "name": "Bachelor of Commerce(Finance With Forensic Accounting)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugpbaphilosophy": {
    "pgmName": "FYUGP BA Philosophy",
    "code": "UCAPHLGS25",
    "workflowId": "84",
    "name": "Bachelor of Arts in Philosophy(with Credits)-Regular-FYUGP-2025-Philosophy-BA Year I SEMESTER I"
  },
  "fyugp ba philosophy": {
    "pgmName": "FYUGP BA Philosophy",
    "code": "UCAPHLGS25",
    "workflowId": "84",
    "name": "Bachelor of Arts in Philosophy(with Credits)-Regular-FYUGP-2025-Philosophy-BA Year I SEMESTER I"
  },
  "bachelorofartsinphilosophywithcreditsregularfyugp2025philosophybayearisemesteri": {
    "pgmName": "FYUGP BA Philosophy",
    "code": "UCAPHLGS25",
    "workflowId": "84",
    "name": "Bachelor of Arts in Philosophy(with Credits)-Regular-FYUGP-2025-Philosophy-BA Year I SEMESTER I"
  },
  "bachelor of arts in philosophy(with credits)-regular-fyugp-2025-philosophy-ba year i semester i": {
    "pgmName": "FYUGP BA Philosophy",
    "code": "UCAPHLGS25",
    "workflowId": "84",
    "name": "Bachelor of Arts in Philosophy(with Credits)-Regular-FYUGP-2025-Philosophy-BA Year I SEMESTER I"
  },
  "ucaphlgs25": {
    "pgmName": "FYUGP BA Philosophy",
    "code": "UCAPHLGS25",
    "workflowId": "84",
    "name": "Bachelor of Arts in Philosophy(with Credits)-Regular-FYUGP-2025-Philosophy-BA Year I SEMESTER I"
  },
  "fyugpbscplantscience": {
    "pgmName": "FYUGP BSc Plant Science",
    "code": "UCSPLSGS25",
    "workflowId": "124",
    "name": "Bachelor of Science in Plant Science(with Credits)-Regular-FYUGP-2025-Plant Science-BSc Year I SEMESTER I"
  },
  "fyugp bsc plant science": {
    "pgmName": "FYUGP BSc Plant Science",
    "code": "UCSPLSGS25",
    "workflowId": "124",
    "name": "Bachelor of Science in Plant Science(with Credits)-Regular-FYUGP-2025-Plant Science-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinplantsciencewithcreditsregularfyugp2025plantsciencebscyearisemesteri": {
    "pgmName": "FYUGP BSc Plant Science",
    "code": "UCSPLSGS25",
    "workflowId": "124",
    "name": "Bachelor of Science in Plant Science(with Credits)-Regular-FYUGP-2025-Plant Science-BSc Year I SEMESTER I"
  },
  "bachelor of science in plant science(with credits)-regular-fyugp-2025-plant science-bsc year i semester i": {
    "pgmName": "FYUGP BSc Plant Science",
    "code": "UCSPLSGS25",
    "workflowId": "124",
    "name": "Bachelor of Science in Plant Science(with Credits)-Regular-FYUGP-2025-Plant Science-BSc Year I SEMESTER I"
  },
  "ucsplsgs25": {
    "pgmName": "FYUGP BSc Plant Science",
    "code": "UCSPLSGS25",
    "workflowId": "124",
    "name": "Bachelor of Science in Plant Science(with Credits)-Regular-FYUGP-2025-Plant Science-BSc Year I SEMESTER I"
  },
  "fyugpbafunctionalhindi": {
    "pgmName": "FYUGP BA Functional Hindi",
    "code": "UCAFHIGS25",
    "workflowId": "79",
    "name": "Bachelor of Arts in Functional Hindi(with Credits)-Regular-FYUGP-2025-Functional Hindi-BA Year I SEMESTER I"
  },
  "fyugp ba functional hindi": {
    "pgmName": "FYUGP BA Functional Hindi",
    "code": "UCAFHIGS25",
    "workflowId": "79",
    "name": "Bachelor of Arts in Functional Hindi(with Credits)-Regular-FYUGP-2025-Functional Hindi-BA Year I SEMESTER I"
  },
  "bachelorofartsinfunctionalhindiwithcreditsregularfyugp2025functionalhindibayearisemesteri": {
    "pgmName": "FYUGP BA Functional Hindi",
    "code": "UCAFHIGS25",
    "workflowId": "79",
    "name": "Bachelor of Arts in Functional Hindi(with Credits)-Regular-FYUGP-2025-Functional Hindi-BA Year I SEMESTER I"
  },
  "bachelor of arts in functional hindi(with credits)-regular-fyugp-2025-functional hindi-ba year i semester i": {
    "pgmName": "FYUGP BA Functional Hindi",
    "code": "UCAFHIGS25",
    "workflowId": "79",
    "name": "Bachelor of Arts in Functional Hindi(with Credits)-Regular-FYUGP-2025-Functional Hindi-BA Year I SEMESTER I"
  },
  "ucafhigs25": {
    "pgmName": "FYUGP BA Functional Hindi",
    "code": "UCAFHIGS25",
    "workflowId": "79",
    "name": "Bachelor of Arts in Functional Hindi(with Credits)-Regular-FYUGP-2025-Functional Hindi-BA Year I SEMESTER I"
  },
  "fyugpbscforestry": {
    "pgmName": "FYUGP BSc Forestry",
    "code": "UCSFORGS25",
    "workflowId": "115",
    "name": "Bachelor of Science in Forestry(with Credits)-Regular-FYUGP-2025-Forestry-BSc Year I SEMESTER I"
  },
  "fyugp bsc forestry": {
    "pgmName": "FYUGP BSc Forestry",
    "code": "UCSFORGS25",
    "workflowId": "115",
    "name": "Bachelor of Science in Forestry(with Credits)-Regular-FYUGP-2025-Forestry-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinforestrywithcreditsregularfyugp2025forestrybscyearisemesteri": {
    "pgmName": "FYUGP BSc Forestry",
    "code": "UCSFORGS25",
    "workflowId": "115",
    "name": "Bachelor of Science in Forestry(with Credits)-Regular-FYUGP-2025-Forestry-BSc Year I SEMESTER I"
  },
  "bachelor of science in forestry(with credits)-regular-fyugp-2025-forestry-bsc year i semester i": {
    "pgmName": "FYUGP BSc Forestry",
    "code": "UCSFORGS25",
    "workflowId": "115",
    "name": "Bachelor of Science in Forestry(with Credits)-Regular-FYUGP-2025-Forestry-BSc Year I SEMESTER I"
  },
  "ucsforgs25": {
    "pgmName": "FYUGP BSc Forestry",
    "code": "UCSFORGS25",
    "workflowId": "115",
    "name": "Bachelor of Science in Forestry(with Credits)-Regular-FYUGP-2025-Forestry-BSc Year I SEMESTER I"
  },
  "fyugpbmmcbachelorofmultimediacommunication": {
    "pgmName": "FYUGP BMMC Bachelor of Multimedia & Communication",
    "code": "UCBJMCGS25",
    "workflowId": "132",
    "name": "Bachelor of  Journalism with Multimedia and Communication (with Credits)-Regular-FYUGP-2025-BJMC-BJMC Year I SEMESTER I"
  },
  "fyugp bmmc bachelor of multimedia & communication": {
    "pgmName": "FYUGP BMMC Bachelor of Multimedia & Communication",
    "code": "UCBJMCGS25",
    "workflowId": "132",
    "name": "Bachelor of  Journalism with Multimedia and Communication (with Credits)-Regular-FYUGP-2025-BJMC-BJMC Year I SEMESTER I"
  },
  "bachelorofjournalismwithmultimediaandcommunicationwithcreditsregularfyugp2025bjmcbjmcyearisemesteri": {
    "pgmName": "FYUGP BMMC Bachelor of Multimedia & Communication",
    "code": "UCBJMCGS25",
    "workflowId": "132",
    "name": "Bachelor of  Journalism with Multimedia and Communication (with Credits)-Regular-FYUGP-2025-BJMC-BJMC Year I SEMESTER I"
  },
  "bachelor of  journalism with multimedia and communication (with credits)-regular-fyugp-2025-bjmc-bjmc year i semester i": {
    "pgmName": "FYUGP BMMC Bachelor of Multimedia & Communication",
    "code": "UCBJMCGS25",
    "workflowId": "132",
    "name": "Bachelor of  Journalism with Multimedia and Communication (with Credits)-Regular-FYUGP-2025-BJMC-BJMC Year I SEMESTER I"
  },
  "ucbjmcgs25": {
    "pgmName": "FYUGP BMMC Bachelor of Multimedia & Communication",
    "code": "UCBJMCGS25",
    "workflowId": "132",
    "name": "Bachelor of  Journalism with Multimedia and Communication (with Credits)-Regular-FYUGP-2025-BJMC-BJMC Year I SEMESTER I"
  },
  "fyugpbcomdataanalytics": {
    "pgmName": "FYUGP Bcom Data Analytics",
    "code": "UCCCOMDAGS25",
    "workflowId": "98",
    "name": "Bachelor of Commerce(Data Analytics )(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugp bcom data analytics": {
    "pgmName": "FYUGP Bcom Data Analytics",
    "code": "UCCCOMDAGS25",
    "workflowId": "98",
    "name": "Bachelor of Commerce(Data Analytics )(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelorofcommercedataanalyticswithcreditsregularfyugp2025commercebcomyearisemesteri": {
    "pgmName": "FYUGP Bcom Data Analytics",
    "code": "UCCCOMDAGS25",
    "workflowId": "98",
    "name": "Bachelor of Commerce(Data Analytics )(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelor of commerce(data analytics )(with credits)-regular-fyugp-2025-commerce-bcom year i semester i": {
    "pgmName": "FYUGP Bcom Data Analytics",
    "code": "UCCCOMDAGS25",
    "workflowId": "98",
    "name": "Bachelor of Commerce(Data Analytics )(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "ucccomdags25": {
    "pgmName": "FYUGP Bcom Data Analytics",
    "code": "UCCCOMDAGS25",
    "workflowId": "98",
    "name": "Bachelor of Commerce(Data Analytics )(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugpbcommarketing": {
    "pgmName": "FYUGP BCom Marketing",
    "code": "UCCCMKGS25",
    "workflowId": "102",
    "name": "Bachelor of Commerce(Marketing)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugp bcom marketing": {
    "pgmName": "FYUGP BCom Marketing",
    "code": "UCCCMKGS25",
    "workflowId": "102",
    "name": "Bachelor of Commerce(Marketing)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelorofcommercemarketingwithcreditsregularfyugp2025commercebcomyearisemesteri": {
    "pgmName": "FYUGP BCom Marketing",
    "code": "UCCCMKGS25",
    "workflowId": "102",
    "name": "Bachelor of Commerce(Marketing)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelor of commerce(marketing)(with credits)-regular-fyugp-2025-commerce-bcom year i semester i": {
    "pgmName": "FYUGP BCom Marketing",
    "code": "UCCCMKGS25",
    "workflowId": "102",
    "name": "Bachelor of Commerce(Marketing)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "ucccmkgs25": {
    "pgmName": "FYUGP BCom Marketing",
    "code": "UCCCMKGS25",
    "workflowId": "102",
    "name": "Bachelor of Commerce(Marketing)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugpbasocialsciences": {
    "pgmName": "FYUGP BA Social Sciences",
    "code": "UCASSHGS25",
    "workflowId": "87",
    "name": "Bachelor of Arts in Social Science - History(with Credits)-Regular-FYUGP-2025-Social Science - History-BA Year I SEMESTER I"
  },
  "fyugp ba social sciences": {
    "pgmName": "FYUGP BA Social Sciences",
    "code": "UCASSHGS25",
    "workflowId": "87",
    "name": "Bachelor of Arts in Social Science - History(with Credits)-Regular-FYUGP-2025-Social Science - History-BA Year I SEMESTER I"
  },
  "bachelorofartsinsocialsciencehistorywithcreditsregularfyugp2025socialsciencehistorybayearisemesteri": {
    "pgmName": "FYUGP BA Social Sciences",
    "code": "UCASSHGS25",
    "workflowId": "87",
    "name": "Bachelor of Arts in Social Science - History(with Credits)-Regular-FYUGP-2025-Social Science - History-BA Year I SEMESTER I"
  },
  "bachelor of arts in social science - history(with credits)-regular-fyugp-2025-social science - history-ba year i semester i": {
    "pgmName": "FYUGP BA Social Sciences",
    "code": "UCASSHGS25",
    "workflowId": "87",
    "name": "Bachelor of Arts in Social Science - History(with Credits)-Regular-FYUGP-2025-Social Science - History-BA Year I SEMESTER I"
  },
  "ucasshgs25": {
    "pgmName": "FYUGP BA Social Sciences",
    "code": "UCASSHGS25",
    "workflowId": "87",
    "name": "Bachelor of Arts in Social Science - History(with Credits)-Regular-FYUGP-2025-Social Science - History-BA Year I SEMESTER I"
  },
  "fyugpbscpsychologyandneurosciences": {
    "pgmName": "FYUGP BSc Psychology and Neurosciences",
    "code": "UCSPNSGS25",
    "workflowId": "126",
    "name": "Bachelor of Science in Psychology and Neurosciences(with Credits)-Regular-FYUGP-2025-Psychology and Neurosciences-BSc Year I SEMESTER I"
  },
  "fyugp bsc psychology and neurosciences": {
    "pgmName": "FYUGP BSc Psychology and Neurosciences",
    "code": "UCSPNSGS25",
    "workflowId": "126",
    "name": "Bachelor of Science in Psychology and Neurosciences(with Credits)-Regular-FYUGP-2025-Psychology and Neurosciences-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinpsychologyandneuroscienceswithcreditsregularfyugp2025psychologyandneurosciencesbscyearisemesteri": {
    "pgmName": "FYUGP BSc Psychology and Neurosciences",
    "code": "UCSPNSGS25",
    "workflowId": "126",
    "name": "Bachelor of Science in Psychology and Neurosciences(with Credits)-Regular-FYUGP-2025-Psychology and Neurosciences-BSc Year I SEMESTER I"
  },
  "bachelor of science in psychology and neurosciences(with credits)-regular-fyugp-2025-psychology and neurosciences-bsc year i semester i": {
    "pgmName": "FYUGP BSc Psychology and Neurosciences",
    "code": "UCSPNSGS25",
    "workflowId": "126",
    "name": "Bachelor of Science in Psychology and Neurosciences(with Credits)-Regular-FYUGP-2025-Psychology and Neurosciences-BSc Year I SEMESTER I"
  },
  "ucspnsgs25": {
    "pgmName": "FYUGP BSc Psychology and Neurosciences",
    "code": "UCSPNSGS25",
    "workflowId": "126",
    "name": "Bachelor of Science in Psychology and Neurosciences(with Credits)-Regular-FYUGP-2025-Psychology and Neurosciences-BSc Year I SEMESTER I"
  },
  "fyugpbscinteriordesigningandfurnishing": {
    "pgmName": "FYUGP BSc Interior Designing and Furnishing",
    "code": "UCSIDFGS25",
    "workflowId": "120",
    "name": "Bachelor of Science in Interior Designing & Furnishing(with Credits)-Regular-FYUGP-2025-Interior Designing & Furnishing-BSc Year I SEMESTER I"
  },
  "fyugp bsc interior designing and furnishing": {
    "pgmName": "FYUGP BSc Interior Designing and Furnishing",
    "code": "UCSIDFGS25",
    "workflowId": "120",
    "name": "Bachelor of Science in Interior Designing & Furnishing(with Credits)-Regular-FYUGP-2025-Interior Designing & Furnishing-BSc Year I SEMESTER I"
  },
  "bachelorofscienceininteriordesigningfurnishingwithcreditsregularfyugp2025interiordesigningfurnishingbscyearisemesteri": {
    "pgmName": "FYUGP BSc Interior Designing and Furnishing",
    "code": "UCSIDFGS25",
    "workflowId": "120",
    "name": "Bachelor of Science in Interior Designing & Furnishing(with Credits)-Regular-FYUGP-2025-Interior Designing & Furnishing-BSc Year I SEMESTER I"
  },
  "bachelor of science in interior designing & furnishing(with credits)-regular-fyugp-2025-interior designing & furnishing-bsc year i semester i": {
    "pgmName": "FYUGP BSc Interior Designing and Furnishing",
    "code": "UCSIDFGS25",
    "workflowId": "120",
    "name": "Bachelor of Science in Interior Designing & Furnishing(with Credits)-Regular-FYUGP-2025-Interior Designing & Furnishing-BSc Year I SEMESTER I"
  },
  "ucsidfgs25": {
    "pgmName": "FYUGP BSc Interior Designing and Furnishing",
    "code": "UCSIDFGS25",
    "workflowId": "120",
    "name": "Bachelor of Science in Interior Designing & Furnishing(with Credits)-Regular-FYUGP-2025-Interior Designing & Furnishing-BSc Year I SEMESTER I"
  },
  "fyugpbscnutritiondietetics": {
    "pgmName": "FYUGP BSC Nutrition & Dietetics",
    "code": "UCSBNDGS26",
    "workflowId": "508",
    "name": "Bachelor of Science in Nutrition and Dietetics(with Credits)-Regular-FYUGP-2026-Nutrition and Dietetics-BSc Year I SEMESTER I"
  },
  "fyugp bsc nutrition & dietetics": {
    "pgmName": "FYUGP BSC Nutrition & Dietetics",
    "code": "UCSBNDGS26",
    "workflowId": "508",
    "name": "Bachelor of Science in Nutrition and Dietetics(with Credits)-Regular-FYUGP-2026-Nutrition and Dietetics-BSc Year I SEMESTER I"
  },
  "bachelorofscienceinnutritionanddieteticswithcreditsregularfyugp2026nutritionanddieteticsbscyearisemesteri": {
    "pgmName": "FYUGP BSC Nutrition & Dietetics",
    "code": "UCSBNDGS26",
    "workflowId": "508",
    "name": "Bachelor of Science in Nutrition and Dietetics(with Credits)-Regular-FYUGP-2026-Nutrition and Dietetics-BSc Year I SEMESTER I"
  },
  "bachelor of science in nutrition and dietetics(with credits)-regular-fyugp-2026-nutrition and dietetics-bsc year i semester i": {
    "pgmName": "FYUGP BSC Nutrition & Dietetics",
    "code": "UCSBNDGS26",
    "workflowId": "508",
    "name": "Bachelor of Science in Nutrition and Dietetics(with Credits)-Regular-FYUGP-2026-Nutrition and Dietetics-BSc Year I SEMESTER I"
  },
  "ucsbndgs26": {
    "pgmName": "FYUGP BSC Nutrition & Dietetics",
    "code": "UCSBNDGS26",
    "workflowId": "508",
    "name": "Bachelor of Science in Nutrition and Dietetics(with Credits)-Regular-FYUGP-2026-Nutrition and Dietetics-BSc Year I SEMESTER I"
  },
  "fyugpbcaartificialintelligence": {
    "pgmName": "FYUGP BCA Artificial Intelligence",
    "code": "UCSBCAAIGS25",
    "workflowId": "103",
    "name": "Bachelor of Computer Application Artificial Intelligence(with Credits)-Regular-FYUGP-2025-Computer Application-BCA Year I SEMESTER I"
  },
  "fyugp bca artificial intelligence": {
    "pgmName": "FYUGP BCA Artificial Intelligence",
    "code": "UCSBCAAIGS25",
    "workflowId": "103",
    "name": "Bachelor of Computer Application Artificial Intelligence(with Credits)-Regular-FYUGP-2025-Computer Application-BCA Year I SEMESTER I"
  },
  "bachelorofcomputerapplicationartificialintelligencewithcreditsregularfyugp2025computerapplicationbcayearisemesteri": {
    "pgmName": "FYUGP BCA Artificial Intelligence",
    "code": "UCSBCAAIGS25",
    "workflowId": "103",
    "name": "Bachelor of Computer Application Artificial Intelligence(with Credits)-Regular-FYUGP-2025-Computer Application-BCA Year I SEMESTER I"
  },
  "bachelor of computer application artificial intelligence(with credits)-regular-fyugp-2025-computer application-bca year i semester i": {
    "pgmName": "FYUGP BCA Artificial Intelligence",
    "code": "UCSBCAAIGS25",
    "workflowId": "103",
    "name": "Bachelor of Computer Application Artificial Intelligence(with Credits)-Regular-FYUGP-2025-Computer Application-BCA Year I SEMESTER I"
  },
  "ucsbcaaigs25": {
    "pgmName": "FYUGP BCA Artificial Intelligence",
    "code": "UCSBCAAIGS25",
    "workflowId": "103",
    "name": "Bachelor of Computer Application Artificial Intelligence(with Credits)-Regular-FYUGP-2025-Computer Application-BCA Year I SEMESTER I"
  },
  "fyugpbsccomputersciencewithaimachinelearning": {
    "pgmName": "FYUGP BSc.Computer Science with AI & Machine learning",
    "code": "UCSCSAIGS25",
    "workflowId": "111",
    "name": "Bachelor of Science in Computer Science with Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Computer Science with Artificial Intelligence and Machine Learning-BSc Year I SEMESTER I"
  },
  "fyugp bsc.computer science with ai & machine learning": {
    "pgmName": "FYUGP BSc.Computer Science with AI & Machine learning",
    "code": "UCSCSAIGS25",
    "workflowId": "111",
    "name": "Bachelor of Science in Computer Science with Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Computer Science with Artificial Intelligence and Machine Learning-BSc Year I SEMESTER I"
  },
  "bachelorofscienceincomputersciencewithartificialintelligenceandmachinelearningwithcreditsregularfyugp2025computersciencewithartificialintelligenceandmachinelearningbscyearisemesteri": {
    "pgmName": "FYUGP BSc.Computer Science with AI & Machine learning",
    "code": "UCSCSAIGS25",
    "workflowId": "111",
    "name": "Bachelor of Science in Computer Science with Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Computer Science with Artificial Intelligence and Machine Learning-BSc Year I SEMESTER I"
  },
  "bachelor of science in computer science with artificial intelligence and machine learning(with credits)-regular-fyugp-2025-computer science with artificial intelligence and machine learning-bsc year i semester i": {
    "pgmName": "FYUGP BSc.Computer Science with AI & Machine learning",
    "code": "UCSCSAIGS25",
    "workflowId": "111",
    "name": "Bachelor of Science in Computer Science with Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Computer Science with Artificial Intelligence and Machine Learning-BSc Year I SEMESTER I"
  },
  "ucscsaigs25": {
    "pgmName": "FYUGP BSc.Computer Science with AI & Machine learning",
    "code": "UCSCSAIGS25",
    "workflowId": "111",
    "name": "Bachelor of Science in Computer Science with Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Computer Science with Artificial Intelligence and Machine Learning-BSc Year I SEMESTER I"
  },
  "fyugpbcadatascience": {
    "pgmName": "FYUGP BCA Data Science",
    "code": "UCCBDSGS26",
    "workflowId": "504",
    "name": "Bachelor of Computer Application Data Science(with Credits)-Regular-FYUGP-2026-Computer Application-BSc Year I SEMESTER I"
  },
  "fyugp bca data science": {
    "pgmName": "FYUGP BCA Data Science",
    "code": "UCCBDSGS26",
    "workflowId": "504",
    "name": "Bachelor of Computer Application Data Science(with Credits)-Regular-FYUGP-2026-Computer Application-BSc Year I SEMESTER I"
  },
  "bachelorofcomputerapplicationdatasciencewithcreditsregularfyugp2026computerapplicationbscyearisemesteri": {
    "pgmName": "FYUGP BCA Data Science",
    "code": "UCCBDSGS26",
    "workflowId": "504",
    "name": "Bachelor of Computer Application Data Science(with Credits)-Regular-FYUGP-2026-Computer Application-BSc Year I SEMESTER I"
  },
  "bachelor of computer application data science(with credits)-regular-fyugp-2026-computer application-bsc year i semester i": {
    "pgmName": "FYUGP BCA Data Science",
    "code": "UCCBDSGS26",
    "workflowId": "504",
    "name": "Bachelor of Computer Application Data Science(with Credits)-Regular-FYUGP-2026-Computer Application-BSc Year I SEMESTER I"
  },
  "uccbdsgs26": {
    "pgmName": "FYUGP BCA Data Science",
    "code": "UCCBDSGS26",
    "workflowId": "504",
    "name": "Bachelor of Computer Application Data Science(with Credits)-Regular-FYUGP-2026-Computer Application-BSc Year I SEMESTER I"
  },
  "fyugpbscdatascienceandlogistics": {
    "pgmName": "FYUGP BSc Data Science and Logistics",
    "code": "UCCDSLGS26",
    "workflowId": "505",
    "name": "Bachelor of Science Data Science & Logistics(with Credits)-Regular-FYUGP-2026-Data Science & Logistics-BSc Year I SEMESTER I"
  },
  "fyugp bsc data science and logistics": {
    "pgmName": "FYUGP BSc Data Science and Logistics",
    "code": "UCCDSLGS26",
    "workflowId": "505",
    "name": "Bachelor of Science Data Science & Logistics(with Credits)-Regular-FYUGP-2026-Data Science & Logistics-BSc Year I SEMESTER I"
  },
  "bachelorofsciencedatasciencelogisticswithcreditsregularfyugp2026datasciencelogisticsbscyearisemesteri": {
    "pgmName": "FYUGP BSc Data Science and Logistics",
    "code": "UCCDSLGS26",
    "workflowId": "505",
    "name": "Bachelor of Science Data Science & Logistics(with Credits)-Regular-FYUGP-2026-Data Science & Logistics-BSc Year I SEMESTER I"
  },
  "bachelor of science data science & logistics(with credits)-regular-fyugp-2026-data science & logistics-bsc year i semester i": {
    "pgmName": "FYUGP BSc Data Science and Logistics",
    "code": "UCCDSLGS26",
    "workflowId": "505",
    "name": "Bachelor of Science Data Science & Logistics(with Credits)-Regular-FYUGP-2026-Data Science & Logistics-BSc Year I SEMESTER I"
  },
  "uccdslgs26": {
    "pgmName": "FYUGP BSc Data Science and Logistics",
    "code": "UCCDSLGS26",
    "workflowId": "505",
    "name": "Bachelor of Science Data Science & Logistics(with Credits)-Regular-FYUGP-2026-Data Science & Logistics-BSc Year I SEMESTER I"
  },
  "fyugpbscdatascience": {
    "pgmName": "FYUGP BSc Data Science",
    "code": "UCCDASGS26",
    "workflowId": "506",
    "name": "Bachelor of Science in Data Science(with Credits)-Regular-FYUGP-2026-Data Science-BSc Year I SEMESTER I"
  },
  "fyugp bsc data science": {
    "pgmName": "FYUGP BSc Data Science",
    "code": "UCCDASGS26",
    "workflowId": "506",
    "name": "Bachelor of Science in Data Science(with Credits)-Regular-FYUGP-2026-Data Science-BSc Year I SEMESTER I"
  },
  "bachelorofscienceindatasciencewithcreditsregularfyugp2026datasciencebscyearisemesteri": {
    "pgmName": "FYUGP BSc Data Science",
    "code": "UCCDASGS26",
    "workflowId": "506",
    "name": "Bachelor of Science in Data Science(with Credits)-Regular-FYUGP-2026-Data Science-BSc Year I SEMESTER I"
  },
  "bachelor of science in data science(with credits)-regular-fyugp-2026-data science-bsc year i semester i": {
    "pgmName": "FYUGP BSc Data Science",
    "code": "UCCDASGS26",
    "workflowId": "506",
    "name": "Bachelor of Science in Data Science(with Credits)-Regular-FYUGP-2026-Data Science-BSc Year I SEMESTER I"
  },
  "uccdasgs26": {
    "pgmName": "FYUGP BSc Data Science",
    "code": "UCCDASGS26",
    "workflowId": "506",
    "name": "Bachelor of Science in Data Science(with Credits)-Regular-FYUGP-2026-Data Science-BSc Year I SEMESTER I"
  },
  "fyugpbabharathanatyam": {
    "pgmName": "FYUGP BA Bharathanatyam",
    "code": "UCABHAGS25",
    "workflowId": "73",
    "name": "Bachelor of  Arts in Bharatanatyam(with Credits)-Regular-FYUGP-2025-Bharatanatyam-BA Year I SEMESTER I"
  },
  "fyugp ba bharathanatyam": {
    "pgmName": "FYUGP BA Bharathanatyam",
    "code": "UCABHAGS25",
    "workflowId": "73",
    "name": "Bachelor of  Arts in Bharatanatyam(with Credits)-Regular-FYUGP-2025-Bharatanatyam-BA Year I SEMESTER I"
  },
  "bachelorofartsinbharatanatyamwithcreditsregularfyugp2025bharatanatyambayearisemesteri": {
    "pgmName": "FYUGP BA Bharathanatyam",
    "code": "UCABHAGS25",
    "workflowId": "73",
    "name": "Bachelor of  Arts in Bharatanatyam(with Credits)-Regular-FYUGP-2025-Bharatanatyam-BA Year I SEMESTER I"
  },
  "bachelor of  arts in bharatanatyam(with credits)-regular-fyugp-2025-bharatanatyam-ba year i semester i": {
    "pgmName": "FYUGP BA Bharathanatyam",
    "code": "UCABHAGS25",
    "workflowId": "73",
    "name": "Bachelor of  Arts in Bharatanatyam(with Credits)-Regular-FYUGP-2025-Bharatanatyam-BA Year I SEMESTER I"
  },
  "ucabhags25": {
    "pgmName": "FYUGP BA Bharathanatyam",
    "code": "UCABHAGS25",
    "workflowId": "73",
    "name": "Bachelor of  Arts in Bharatanatyam(with Credits)-Regular-FYUGP-2025-Bharatanatyam-BA Year I SEMESTER I"
  },
  "fyugpbamusickarnatic": {
    "pgmName": "FYUGP BA Music(Karnatic)",
    "code": "UCACNMS25",
    "workflowId": "74",
    "name": "Bachelor of  Arts in Carnatic Music(with Credits)-Regular-FYUGP-2025-Carnatic Music-BA Year I SEMESTER I"
  },
  "fyugp ba music(karnatic)": {
    "pgmName": "FYUGP BA Music(Karnatic)",
    "code": "UCACNMS25",
    "workflowId": "74",
    "name": "Bachelor of  Arts in Carnatic Music(with Credits)-Regular-FYUGP-2025-Carnatic Music-BA Year I SEMESTER I"
  },
  "bachelorofartsincarnaticmusicwithcreditsregularfyugp2025carnaticmusicbayearisemesteri": {
    "pgmName": "FYUGP BA Music(Karnatic)",
    "code": "UCACNMS25",
    "workflowId": "74",
    "name": "Bachelor of  Arts in Carnatic Music(with Credits)-Regular-FYUGP-2025-Carnatic Music-BA Year I SEMESTER I"
  },
  "bachelor of  arts in carnatic music(with credits)-regular-fyugp-2025-carnatic music-ba year i semester i": {
    "pgmName": "FYUGP BA Music(Karnatic)",
    "code": "UCACNMS25",
    "workflowId": "74",
    "name": "Bachelor of  Arts in Carnatic Music(with Credits)-Regular-FYUGP-2025-Carnatic Music-BA Year I SEMESTER I"
  },
  "ucacnms25": {
    "pgmName": "FYUGP BA Music(Karnatic)",
    "code": "UCACNMS25",
    "workflowId": "74",
    "name": "Bachelor of  Arts in Carnatic Music(with Credits)-Regular-FYUGP-2025-Carnatic Music-BA Year I SEMESTER I"
  },
  "fyugpbcomwithcomputerapplicationspecial": {
    "pgmName": "FYUGP BCom with Computer Application - Special",
    "code": "UCCCMCASPGS25",
    "workflowId": "135",
    "name": "Bachelor of Commerce(Computer Application) - Special Batch(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "fyugp bcom with computer application - special": {
    "pgmName": "FYUGP BCom with Computer Application - Special",
    "code": "UCCCMCASPGS25",
    "workflowId": "135",
    "name": "Bachelor of Commerce(Computer Application) - Special Batch(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelorofcommercecomputerapplicationspecialbatchwithcreditsregularfyugp2025commercebcomyearisemesteri": {
    "pgmName": "FYUGP BCom with Computer Application - Special",
    "code": "UCCCMCASPGS25",
    "workflowId": "135",
    "name": "Bachelor of Commerce(Computer Application) - Special Batch(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bachelor of commerce(computer application) - special batch(with credits)-regular-fyugp-2025-commerce-bcom year i semester i": {
    "pgmName": "FYUGP BCom with Computer Application - Special",
    "code": "UCCCMCASPGS25",
    "workflowId": "135",
    "name": "Bachelor of Commerce(Computer Application) - Special Batch(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "ucccmcaspgs25": {
    "pgmName": "FYUGP BCom with Computer Application - Special",
    "code": "UCCCMCASPGS25",
    "workflowId": "135",
    "name": "Bachelor of Commerce(Computer Application) - Special Batch(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  },
  "bbr": {
    "code": "PFMBAGA25",
    "workflowId": "162",
    "pgmName": "Bachelor of Business Administration",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2024-Business Administration"
  },
  "bba": {
    "code": "UCCAAMGS25",
    "workflowId": "95",
    "pgmName": "Bachelor of Business Administration",
    "name": "Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-Business Administration-BBA Year I SEMESTER I"
  },
  "aeg": {
    "code": "UCAENGGS25",
    "workflowId": "77",
    "pgmName": "Bachelor of Arts in English",
    "name": "Bachelor of Arts in English(with Credits)-Regular-FYUGP-2025-English-BA Year I SEMESTER I"
  },
  "aec": {
    "code": "UCAECOGS25",
    "workflowId": "76",
    "pgmName": "Bachelor of Arts in Economics",
    "name": "Bachelor of Arts in Economics(with Credits)-Regular-FYUGP-2025-Economics-BA Year I SEMESTER I"
  },
  "bca": {
    "code": "UCSBCAGS25",
    "workflowId": "104",
    "pgmName": "Bachelor of Computer Application",
    "name": "Bachelor of Computer Application(with Credits)-Regular-FYUGP-2025-Computer Application-BCA Year I SEMESTER I"
  },
  "ahi": {
    "code": "UCAHISGS25",
    "workflowId": "81",
    "pgmName": "Bachelor of Arts in History",
    "name": "Bachelor of Arts in History(with Credits)-Regular-FYUGP-2025-History-BA Year I SEMESTER I"
  },
  "ttm": {
    "code": "UCBTTMGS25",
    "workflowId": "131",
    "pgmName": "Bachelor of Travel and Tourism management",
    "name": "Bachelor of Travel and Tourism management(with Credits)-Regular-FYUGP-2025-Travel and Tourism Management-BTTM Year I SEMESTER I"
  },
  "ama": {
    "code": "UCAMALGS25",
    "workflowId": "83",
    "pgmName": "Bachelor of Arts in Malayalam",
    "name": "Bachelor of Arts in Malayalam(with Credits)-Regular-FYUGP-2025-Malayalam-BA Year I SEMESTER I"
  },
  "ccs": {
    "code": "UCSCSCGS25",
    "workflowId": "110",
    "pgmName": "Bachelor of Science in Computer Science",
    "name": "Bachelor of Science in Computer Science (with Credits)-Regular-FYUGP-2025-Computer Science-BSc Year I SEMESTER I"
  },
  "cps": {
    "code": "UCAPOSGS25",
    "workflowId": "85",
    "pgmName": "Bachelor of Arts in Political Science",
    "name": "Bachelor of Arts in Political Science(with Credits)-Regular-FYUGP-2025-Political Science-BA SEMESTER I"
  },
  "cms": {
    "code": "UCSMATGS25",
    "workflowId": "122",
    "pgmName": "Bachelor of Science in Mathematics",
    "name": "Bachelor of Science in Mathematics(with Credits)-Regular-FYUGP-2025-Mathematics-BSc Year I SEMESTER I"
  },
  "cph": {
    "code": "UCSPHYGS25",
    "workflowId": "134",
    "pgmName": "Bachelor of Science in Physics",
    "name": "Bachelor of  Science in Physics(with Credits)-Regular-FYUGP-2025-Physics-BSc Year I SEMESTER I"
  },
  "czo": {
    "code": "UCSZLYGS25",
    "workflowId": "129",
    "pgmName": "Bachelor of Science in Zoology",
    "name": "Bachelor of Science in Zoology(with Credits)-Regular-FYUGP-2025-Zoology-BSc Year I SEMESTER I"
  },
  "cch": {
    "code": "UCSCHEGS25",
    "workflowId": "133",
    "pgmName": "Bachelor of Science in Chemistry",
    "name": "Bachelor of  Science  in Chemistry(with Credits)-Regular-FYUGP-2025-Chemistry-BSc Year I SEMESTER I"
  },
  "cbo": {
    "code": "UCSBOTGS25",
    "workflowId": "108",
    "pgmName": "Bachelor of Science in Botany",
    "name": "Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2025-Botany-BSc Year I SEMESTER I"
  },
  "akn": {
    "code": "UCAKANGS25",
    "workflowId": "82",
    "pgmName": "Bachelor of Arts in Kannada",
    "name": "Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada-BA Year I SEMESTER I"
  },
  "bcom": {
    "code": "UCCCCOGS25",
    "workflowId": "96",
    "pgmName": "Bachelor of Commerce",
    "name": "Bachelor of Commerce(Co-operation)(with Credits)-Regular-FYUGP-2025-Commerce-BCom Year I SEMESTER I"
  }
};

export const KANNUR_COLLEGES = [
  {
    "id": "435",
    "code": "435",
    "name": "Department of Anthropology",
    "clgRef": "Department of Anthropology,Dr. Janaki Ammal Campus,Palayad"
  },
  {
    "id": "432",
    "code": "432",
    "name": "School of Behavioural Sciences, Mangattuparamba",
    "clgRef": "Department of Behavioural Sciences,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567"
  },
  {
    "id": "434",
    "code": "434",
    "name": "Department of Commerce and Business Studies",
    "clgRef": "Department of Commerce and Business Studies,DR.P.K.R.M.Campus, Kannur University,Palathadam P.O Nileswaram,Kasargod District,Pin:671314"
  },
  {
    "id": "430",
    "code": "430",
    "name": "Department of Information Technology, Mangattuparamba",
    "clgRef": "Jointly conducted by Dept of IT,Mathematics & Statistics,Mangattuparamba Campus, Kannur University Campus P. O, Kannur - 670 567"
  },
  {
    "id": "433",
    "code": "433",
    "name": "Department of Physics, Swami Anandatheertha Campus",
    "clgRef": "Jointly conducted by Dept of Physics & Chemistry,Swami Anandatheertha Campus, Payyannur P.O. Edat,Pin. 670 327"
  },
  {
    "id": "131",
    "code": "131",
    "name": "Department of Economics",
    "clgRef": "Department of Economics,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567"
  },
  {
    "id": "125",
    "code": "125",
    "name": "Department of Geography",
    "clgRef": "Department of Geography,Swami Anandatheertha Campus, Payyannur P.O. Edat, Pin. 670 327"
  },
  {
    "id": "133",
    "code": "133",
    "name": "Department of Management Studies",
    "clgRef": "Department of Management Studies,Thavakkara Campus,Thavakkara,pin:670002"
  },
  {
    "id": "128",
    "code": "128",
    "name": "Department of Environmental Studies",
    "clgRef": "Department of Environmental Science,Kannur University, Mangattuparamba Campus K U Campus P.O,Kannur,"
  },
  {
    "id": "124",
    "code": "124",
    "name": "Department of History",
    "clgRef": "Department of History,Kannur University, Thalassery Campus,Palayad P.O"
  },
  {
    "id": "130",
    "code": "130",
    "name": "Department of Studies in English",
    "clgRef": "Department of English,Dr. Janaki Ammal Campus,Palayad,Thalassery,Pin : 670661"
  },
  {
    "id": "129",
    "code": "129",
    "name": "Department of Mathematical Sciences",
    "clgRef": "Jointly Conducted by Statistical Sciences and Mathematical Sciences,Mangattuparamba Campus,Kannur University Campus P. O, Kannur - 670 567"
  },
  {
    "id": "132",
    "code": "132",
    "name": "IT Education Centre",
    "clgRef": "Information Technology Education Center Palayad,Dr. Janaki Ammal Campus,Palayad,Thalassery,Pin : 670"
  },
  {
    "id": "127",
    "code": "127",
    "name": "Department of Music",
    "clgRef": "Department of Music"
  },
  {
    "id": "431",
    "code": "431",
    "name": "School of Physical Education and Sport Sciences, Mangattuparamba",
    "clgRef": "School of Physical Education and  Sports Sciences"
  },
  {
    "id": "348",
    "code": "348",
    "name": "Darul Irshad Arabic College, Paral",
    "clgRef": "Darul Irshad Arabic College, Paral"
  },
  {
    "id": "359",
    "code": "359",
    "name": "Govt College, Mananthavady",
    "clgRef": "Govt. College Mananthavady, Wayanad"
  },
  {
    "id": "393",
    "code": "393",
    "name": "Nusrathul Islam Arabic College, Kadavathur",
    "clgRef": "NIA College, Kadavathur, Kannur"
  },
  {
    "id": "333",
    "code": "333",
    "name": "Al-Maquar Arabic College, Nadukani",
    "clgRef": "Al-Maquar Arabic College,Darul Aman, Nadukani,Taliparamba"
  },
  {
    "id": "422",
    "code": "422",
    "name": "Thanbeehul Islam Women's College, Naimarmoola",
    "clgRef": "Thanbeehul Islam Womens College, Kasargod"
  },
  {
    "id": "401",
    "code": "401",
    "name": "Sa-Adiya Arabic College, Deli",
    "clgRef": "Sa-Adiya Arabic College, Deli, P.O. Kalanad, Kasaragod"
  },
  {
    "id": "361",
    "code": "361",
    "name": "Kodiyeri Balakrishnan Memorial Government College Thalassery",
    "clgRef": "Kodiyeri Balakrishnan Memorial Govt College, Thalassery, Chokli"
  },
  {
    "id": "330",
    "code": "330",
    "name": "Government Brennen College, Thalassery",
    "clgRef": "Government Brennen College, Thalassery, Kannur"
  },
  {
    "id": "407",
    "code": "407",
    "name": "Sir Syed College,Taliparamba",
    "clgRef": "Sir Syed College, Taliparamba, Kannur"
  },
  {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  {
    "id": "369",
    "code": "369",
    "name": "Kuniya College of Arts & Science, Kuniya, Kasaragod",
    "clgRef": "Kuniya College of Arts & Science, Kuniya, Periya, Kasaragod"
  },
  {
    "id": "370",
    "code": "370",
    "name": "Lasya College of Fine Arts,Pilathara",
    "clgRef": "Lasya College of Fine Arts"
  },
  {
    "id": "418",
    "code": "418",
    "name": "St. Pius X College, Rajapuram",
    "clgRef": "St. Pius X College, Rajapuram, Kanhangad"
  },
  {
    "id": "359",
    "code": "359",
    "name": "Govt College, Mananthavady",
    "clgRef": "Govt. College, Mananthavadi,Nalloornad P.O, Wayanad"
  },
  {
    "id": "374",
    "code": "374",
    "name": "Malabar Islamic Complex Arts and Science College, Thekkil",
    "clgRef": "Malabar Islamic Complex-Arts & Science College, Mahinabad, Thekkil"
  },
  {
    "id": "368",
    "code": "368",
    "name": "K.M.M Govt Women's College, Kannur",
    "clgRef": "K.M.M. Govt. Women’s College,Pallikkunnu, Kannur"
  },
  {
    "id": "368",
    "code": "368",
    "name": "K.M.M Govt Women's College, Kannur",
    "clgRef": "K.M.M. Govt. Women's College, Kannur"
  },
  {
    "id": "395",
    "code": "395",
    "name": "Payyannur College, Payyannur",
    "clgRef": "Payyannur College, Payyannur P, O., Edat, Kannur"
  },
  {
    "id": "411",
    "code": "411",
    "name": "Sree Narayana College,Thottada",
    "clgRef": "Sree Narayana College, Kannur"
  },
  {
    "id": "386",
    "code": "386",
    "name": "Nalanda College of Arts and Science, Perla, Kasargod",
    "clgRef": "Nalanda College of Arts & Science, Perla P.O, Kasaragod"
  },
  {
    "id": "389",
    "code": "389",
    "name": "Nehru Arts and Science College, Kanhangad",
    "clgRef": "Nehru Arts and Science College, Kanhangad, Kasaragod"
  },
  {
    "id": "420",
    "code": "420",
    "name": "Taliparamba Arts and Science College, Kanhirangad",
    "clgRef": "Taliparamba Arts & Science College, Kanhirangad P.O., Taliparamba"
  },
  {
    "id": "385",
    "code": "385",
    "name": "Naher Arts and Science College, Kanhirode",
    "clgRef": "NAHER Arts & Science College, Kanhirode, Kannur"
  },
  {
    "id": "404",
    "code": "404",
    "name": "S.E.S College, Sreekandapuram",
    "clgRef": "SES College, Sreekandapuram, Kannur"
  },
  {
    "id": "410",
    "code": "410",
    "name": "Sree Narayana College of Management Studies, Periya",
    "clgRef": "Sree Narayana College of Management Studies Periya,Haripuram"
  },
  {
    "id": "214",
    "code": "214",
    "name": "Nirmalagiri College, Kuthuparamba",
    "clgRef": "Nirmalagiri College, Kuthuparamba, Kannur"
  },
  {
    "id": "337",
    "code": "337",
    "name": "BEJA Model College of Arts & Science",
    "clgRef": "BEJA Model College of Arts & Science ,Sankanamoola,Beja,Nettanige P.O,Mulleria,Kasargod"
  },
  {
    "id": "355",
    "code": "355",
    "name": "Government Arts and Science College, Kinanoor, Karinthalam",
    "clgRef": "Govt Arts & Science College Kinanoor,Karindalam"
  },
  {
    "id": "332",
    "code": "332",
    "name": "E.K. Nayanar Memorial Govt. College, Elerithattu",
    "clgRef": "E. K. Nayanar Memorial Govt. College, Elerithattu, Nileshwar"
  },
  {
    "id": "328",
    "code": "328",
    "name": "Mahatma Gandhi Arts and Science College, Chendayad",
    "clgRef": "Mahatma Gandhi Arts & Science College, Chendayad P.O., Panur"
  },
  {
    "id": "406",
    "code": "406",
    "name": "SIBGA Institute of Advanced Studies, Irikkur",
    "clgRef": "Sibga Institute of Advanced Studies,Kalliad P.O.,Irikkur, Kannur"
  },
  {
    "id": "387",
    "code": "387",
    "name": "N.A.M College, Kallikandy",
    "clgRef": "N.A.M. College, Kallikandy, Thuvakunnu P.O., Kannur"
  },
  {
    "id": "402",
    "code": "402",
    "name": "Sa-A-Diya Arts and Science College, Koliyadukkam",
    "clgRef": "Sa-A-Diya Arts & Science College, Koliyadukkam, Kalanad"
  },
  {
    "id": "341",
    "code": "341",
    "name": "C.K Nair Arts and Management College, Hosdurg",
    "clgRef": "C.K. Nair Arts & Management College, Padnekat, Kanhangad, Kasaragod"
  },
  {
    "id": "375",
    "code": "375",
    "name": "Malik Dinar College of Graduate Studies, Seethangoli",
    "clgRef": "Malik Dinar College of Graduate Studies, Seethangoli"
  },
  {
    "id": "346",
    "code": "346",
    "name": "Concord Arts and Science College, Muttannur",
    "clgRef": "Concord Arts & Science College, Muttannur, Kannur"
  },
  {
    "id": "351",
    "code": "351",
    "name": "Don Bosco Arts and Science College, Angadikadavu",
    "clgRef": "Don Bosco Arts & Science College, Angadikkadavu, Kannur P.O."
  },
  {
    "id": "418",
    "code": "418",
    "name": "St. Pius X College, Rajapuram",
    "clgRef": "St. Pius X College, Rajapuram, Kasaragod"
  },
  {
    "id": "382",
    "code": "382",
    "name": "Morazha Co-op Arts and Science College, Morazha",
    "clgRef": "Morazha Co-operative Arts & Science College, Morazha P.O., Kannur"
  },
  {
    "id": "424",
    "code": "424",
    "name": "Wadihuda Institute of Research and Advanced Studies, Vilayancode",
    "clgRef": "Wadihuda Institute of Research and Advanced Studies, Vilayancode"
  },
  {
    "id": "360",
    "code": "360",
    "name": "Govt. College, Peringome",
    "clgRef": "Govt. College Peringome, Peringome P.O., Payyannur, Kannur"
  },
  {
    "id": "416",
    "code": "416",
    "name": "St. Mary's Arts & Science College, Cherupanathady",
    "clgRef": "St.Mary's Arts & Science College,cherupanathady,Panathady P.O,Rajapuram Via,Kasargod"
  },
  {
    "id": "120",
    "code": "120",
    "name": "Hermann Gundert college of Advanced Studies, Thalassery",
    "clgRef": "Hermann Gundert College of Advanced Studies, Thalassery"
  },
  {
    "id": "412",
    "code": "412",
    "name": "Sree Narayana Guru College of Advanced Studies, Thottada",
    "clgRef": "Sree Narayana Guru College of Advanced Studies, Thottada, Kannur"
  },
  {
    "id": "421",
    "code": "421",
    "name": "Tellicherry Institute of Advanced Studies",
    "clgRef": "Tellicherry Institute of Advanced Studies,Kundoormala, West Ponniam PO,Thalassery"
  },
  {
    "id": "357",
    "code": "357",
    "name": "Govt. Arts and Science College, Uduma",
    "clgRef": "Govt. Arts & Science College, Uduma, Pallaram, Kasaragod"
  },
  {
    "id": "121",
    "code": "121",
    "name": "Govt. Model Degree College-RUSA, Thrissilery",
    "clgRef": "Govt. Model  Degree College-RUSA Thrissilery ,Mananthavady,Wayanad"
  },
  {
    "id": "347",
    "code": "347",
    "name": "Co-operative Arts and Science College, Madai",
    "clgRef": "Co-Operative Arts & Science College, Madai P.O., Pazhayangadi R.S."
  },
  {
    "id": "344",
    "code": "344",
    "name": "College of Applied Science, Manjeswaram, Kumbla",
    "clgRef": "College of Applied Science, Manjeswaram, Kumbala"
  },
  {
    "id": "329",
    "code": "329",
    "name": "College of Applied Science (IHRD), Payyannur (Neruvambram)",
    "clgRef": "College of Applied Science, Neruvambaram, payyanur, Pazhayangadi P.O."
  },
  {
    "id": "392",
    "code": "392",
    "name": "Nirmalagiri College of Advanced Studies, Kuthuparamba",
    "clgRef": "Nirmalagiri College of Advanced Studies, Nirmalagiri , Kuthuparamba"
  },
  {
    "id": "354",
    "code": "354",
    "name": "E M S Memorial College of Applied Science, Iritty",
    "clgRef": "EMS Memorial College of Applied Science, Vallithode, Iritty, Kannur"
  },
  {
    "id": "350",
    "code": "350",
    "name": "Deva Matha Arts and Science College, Paisakari",
    "clgRef": "Deva Matha Arts & Science College, Paisakari P.O., Kannur"
  },
  {
    "id": "367",
    "code": "367",
    "name": "Khansa Women's College for Advanced Studies, Kumbla, Kasargod",
    "clgRef": "Khansa Women's College for Advanced Studies, Milekallu, Kumbla"
  },
  {
    "id": "378",
    "code": "378",
    "name": "Mary Matha Arts and Science College, Mananthavady",
    "clgRef": "Mary Matha Arts & Science College, Vemom P.O., Mananthavady, Waynad"
  },
  {
    "id": "397",
    "code": "397",
    "name": "Peoples Co-operative Arts and Science College, Munnad",
    "clgRef": "People's Co-operative Arts & Science College, Munnad, Chengala"
  },
  {
    "id": "353",
    "code": "353",
    "name": "Dr.APJ Abdul Kalam College of Professional Studies ,Ulikkal",
    "clgRef": "Dr. APJ AbdulKalam College of Professional Studies,Ulikkal,Kannur"
  },
  {
    "id": "380",
    "code": "380",
    "name": "MM Knowledge Arts and Science College, Thaliparamba",
    "clgRef": "MM Knowledge Arts & Science College, Thaliparamba, Kannur"
  },
  {
    "id": "372",
    "code": "372",
    "name": "Mahatma Gandhi College, Iritty",
    "clgRef": "Mahatma Gandhi College, Iritty, Keezhur P.O., Kannur"
  },
  {
    "id": "417",
    "code": "417",
    "name": "St. Mary's College, Bela",
    "clgRef": "St. Mary's College, Bela, Kasargod"
  },
  {
    "id": "334",
    "code": "334",
    "name": "AMSTECK Arts and Science College, Kalliassery",
    "clgRef": "AMSTECK Arts & Science College, Kalliassery, Ancham Peedika P.O."
  },
  {
    "id": "379",
    "code": "379",
    "name": "M.E.S. College, Naravoor",
    "clgRef": "M.E.S.College, Naravoor South, Kuthuparamba P.O., Kannur"
  },
  {
    "id": "388",
    "code": "388",
    "name": "Navajyothi College, Cherupuzha",
    "clgRef": "Navajyothi College, Cherupuzha, Chunda P.O., Kannur"
  },
  {
    "id": "398",
    "code": "398",
    "name": "Pilathara Co-op Arts and Science College",
    "clgRef": "Pilathara Co-op Arts & Science College, Pazhichiyil, Nareekamvalli P.O."
  },
  {
    "id": "426",
    "code": "426",
    "name": "WMO Imam Gazzali Arts and Science College, Wayanad",
    "clgRef": "WMO Imam Gazzali Arts & Science College, Koolivayal, Panamaram"
  },
  {
    "id": "119",
    "code": "119",
    "name": "Chinmaya Institute of Technology",
    "clgRef": "Chinmaya Institute of Technology Chala"
  },
  {
    "id": "340",
    "code": "340",
    "name": "Chinmaya Arts and Science College for Women, Chala",
    "clgRef": "Chinmaya Arts & Science College for Women, Govindagiri, Chala"
  },
  {
    "id": "403",
    "code": "403",
    "name": "Sanatana Arts and Science College, Kanhangad",
    "clgRef": "Sanatana Arts & Science College, Kottappara, Kanhangad,Kasaragod"
  },
  {
    "id": "363",
    "code": "363",
    "name": "Gurudev Arts and Science College, Mathil",
    "clgRef": "Gurudev Arts & Science College, Mathil, Mathil P.O., Payyanur, Kannur"
  },
  {
    "id": "419",
    "code": "419",
    "name": "Sunrise College of Advanced Studies, Kuttur, Mathamangalam",
    "clgRef": "SUNRISE COLLEGE OF ADVANCED STUDIES, KUTTUR, P.O. KUTTOOR,MATHAMANGALAM(VIA), KANNUR,PIN 670306"
  },
  {
    "id": "352",
    "code": "352",
    "name": "Dr. Ambedkar Arts and Science College, Periya",
    "clgRef": "Dr. Ambedkar Arts & Science College, Sreesailam, Periya"
  },
  {
    "id": "390",
    "code": "390",
    "name": "NEST Institute of Humanities and Basic Sciences, Karivellur",
    "clgRef": "NEST Institute of Humanities and Basic Sciences, Karivellur, Kannur"
  },
  {
    "id": "342",
    "code": "342",
    "name": "College of Applied Science, Cheemeni",
    "clgRef": "College of Applied Science, Cheemeni, Cheruvathur"
  },
  {
    "id": "429",
    "code": "429",
    "name": "Lourde Institute of Science and Technology",
    "clgRef": "Lourde Institute of Science and Technology, Taliparamba"
  },
  {
    "id": "349",
    "code": "349",
    "name": "De Paul Arts and Science College, Edathotty",
    "clgRef": "De Paul Arts & Science College, Edathotty, Kakkayangad P.O, Iritty, Kannur."
  },
  {
    "id": "405",
    "code": "405",
    "name": "Sharaf Arts and Science College, Padne",
    "clgRef": "Sharaf Arts & Science College, Padanne, Kasargod"
  },
  {
    "id": "425",
    "code": "425",
    "name": "Wings Arts & Science College, Padanna",
    "clgRef": "Wings Arts & Science College Padanna,Hosdurg,Kasargod"
  },
  {
    "id": "345",
    "code": "345",
    "name": "College of Applied Science, Pattuvam",
    "clgRef": "College of Applied Science,Kayyamthadam,Ariyil P.O,Pattuvam,Taliparamba"
  },
  {
    "id": "399",
    "code": "399",
    "name": "P.K.K.M. College of Applied Science ,Mananthavady",
    "clgRef": "P.K.K.M. College of Applied Science, Mananthavady"
  },
  {
    "id": "413",
    "code": "413",
    "name": "Sree Narayana Guru College of Arts and Science, Iritty",
    "clgRef": "Sree Narayana Guru College of Arts & Science, Iritty, Kannur"
  },
  {
    "id": "343",
    "code": "343",
    "name": "College of Applied Science, Koothuparamba",
    "clgRef": "College of Applied Science, Kuthuparamba P.O., Kannur"
  },
  {
    "id": "331",
    "code": "331",
    "name": "College of Applied Science, Pinarayi",
    "clgRef": "College of Applied Science, Pinarayi, Kannur"
  },
  {
    "id": "376",
    "code": "376",
    "name": "Mar Thoma College for the Hearing Impaired, Cherkala",
    "clgRef": "Marthoma College for the Hearing Impaired, Cherkala, Kasargod"
  },
  {
    "id": "384",
    "code": "384",
    "name": "MVR Institute of Life Science & Research Studies",
    "clgRef": "MVR Institute of Life Science & Research Studies, Parassinikadavu, Kannur"
  },
  {
    "id": "335",
    "code": "335",
    "name": "College for Costume & Fashion Designing, under IIHT-Kannur",
    "clgRef": "College for Costume and Fashion Designing under IIHT, Thottada P O, Kannur"
  },
  {
    "id": "366",
    "code": "366",
    "name": "Kerala Institute Of Hospitality Management ,Thalassery",
    "clgRef": "Kerala Institute of Hospitality Management update the data"
  }
];

export const COLLEGE_LOOKUP = {
  "119": {
    "id": "119",
    "code": "119",
    "name": "Chinmaya Institute of Technology",
    "clgRef": "Chinmaya Institute of Technology Chala"
  },
  "120": {
    "id": "120",
    "code": "120",
    "name": "Hermann Gundert college of Advanced Studies, Thalassery",
    "clgRef": "Hermann Gundert College of Advanced Studies, Thalassery"
  },
  "121": {
    "id": "121",
    "code": "121",
    "name": "Govt. Model Degree College-RUSA, Thrissilery",
    "clgRef": "Govt. Model  Degree College-RUSA Thrissilery ,Mananthavady,Wayanad"
  },
  "124": {
    "id": "124",
    "code": "124",
    "name": "Department of History",
    "clgRef": "Department of History,Kannur University, Thalassery Campus,Palayad P.O"
  },
  "125": {
    "id": "125",
    "code": "125",
    "name": "Department of Geography",
    "clgRef": "Department of Geography,Swami Anandatheertha Campus, Payyannur P.O. Edat, Pin. 670 327"
  },
  "127": {
    "id": "127",
    "code": "127",
    "name": "Department of Music",
    "clgRef": "Department of Music"
  },
  "128": {
    "id": "128",
    "code": "128",
    "name": "Department of Environmental Studies",
    "clgRef": "Department of Environmental Science,Kannur University, Mangattuparamba Campus K U Campus P.O,Kannur,"
  },
  "129": {
    "id": "129",
    "code": "129",
    "name": "Department of Mathematical Sciences",
    "clgRef": "Jointly Conducted by Statistical Sciences and Mathematical Sciences,Mangattuparamba Campus,Kannur University Campus P. O, Kannur - 670 567"
  },
  "130": {
    "id": "130",
    "code": "130",
    "name": "Department of Studies in English",
    "clgRef": "Department of English,Dr. Janaki Ammal Campus,Palayad,Thalassery,Pin : 670661"
  },
  "131": {
    "id": "131",
    "code": "131",
    "name": "Department of Economics",
    "clgRef": "Department of Economics,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567"
  },
  "132": {
    "id": "132",
    "code": "132",
    "name": "IT Education Centre",
    "clgRef": "Information Technology Education Center Palayad,Dr. Janaki Ammal Campus,Palayad,Thalassery,Pin : 670"
  },
  "133": {
    "id": "133",
    "code": "133",
    "name": "Department of Management Studies",
    "clgRef": "Department of Management Studies,Thavakkara Campus,Thavakkara,pin:670002"
  },
  "200": {
    "id": "359",
    "code": "359",
    "name": "Govt College, Mananthavady",
    "clgRef": "Govt. College, Mananthavadi,Nalloornad P.O, Wayanad"
  },
  "201": {
    "id": "330",
    "code": "330",
    "name": "Government Brennen College, Thalassery",
    "clgRef": "Government Brennen College, Thalassery, Kannur"
  },
  "205": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "207": {
    "id": "368",
    "code": "368",
    "name": "K.M.M Govt Women's College, Kannur",
    "clgRef": "K.M.M. Govt. Women's College, Kannur"
  },
  "209": {
    "id": "395",
    "code": "395",
    "name": "Payyannur College, Payyannur",
    "clgRef": "Payyannur College, Payyannur P, O., Edat, Kannur"
  },
  "211": {
    "id": "407",
    "code": "407",
    "name": "Sir Syed College,Taliparamba",
    "clgRef": "Sir Syed College, Taliparamba, Kannur"
  },
  "212": {
    "id": "411",
    "code": "411",
    "name": "Sree Narayana College,Thottada",
    "clgRef": "Sree Narayana College, Kannur"
  },
  "214": {
    "id": "214",
    "code": "214",
    "name": "Nirmalagiri College, Kuthuparamba",
    "clgRef": "Nirmalagiri College, Kuthuparamba, Kannur"
  },
  "215": {
    "id": "372",
    "code": "372",
    "name": "Mahatma Gandhi College, Iritty",
    "clgRef": "Mahatma Gandhi College, Iritty, Keezhur P.O., Kannur"
  },
  "216": {
    "id": "387",
    "code": "387",
    "name": "N.A.M College, Kallikandy",
    "clgRef": "N.A.M. College, Kallikandy, Thuvakunnu P.O., Kannur"
  },
  "241": {
    "id": "389",
    "code": "389",
    "name": "Nehru Arts and Science College, Kanhangad",
    "clgRef": "Nehru Arts and Science College, Kanhangad, Kasaragod"
  },
  "251": {
    "id": "418",
    "code": "418",
    "name": "St. Pius X College, Rajapuram",
    "clgRef": "St. Pius X College, Rajapuram, Kasaragod"
  },
  "265": {
    "id": "404",
    "code": "404",
    "name": "S.E.S College, Sreekandapuram",
    "clgRef": "SES College, Sreekandapuram, Kannur"
  },
  "266": {
    "id": "424",
    "code": "424",
    "name": "Wadihuda Institute of Research and Advanced Studies, Vilayancode",
    "clgRef": "Wadihuda Institute of Research and Advanced Studies, Vilayancode"
  },
  "304": {
    "id": "434",
    "code": "434",
    "name": "Department of Commerce and Business Studies",
    "clgRef": "Department of Commerce and Business Studies,DR.P.K.R.M.Campus, Kannur University,Palathadam P.O Nileswaram,Kasargod District,Pin:671314"
  },
  "305": {
    "id": "432",
    "code": "432",
    "name": "School of Behavioural Sciences, Mangattuparamba",
    "clgRef": "Department of Behavioural Sciences,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567"
  },
  "306": {
    "id": "430",
    "code": "430",
    "name": "Department of Information Technology, Mangattuparamba",
    "clgRef": "Jointly conducted by Dept of IT,Mathematics & Statistics,Mangattuparamba Campus, Kannur University Campus P. O, Kannur - 670 567"
  },
  "307": {
    "id": "433",
    "code": "433",
    "name": "Department of Physics, Swami Anandatheertha Campus",
    "clgRef": "Jointly conducted by Dept of Physics & Chemistry,Swami Anandatheertha Campus, Payyannur P.O. Edat,Pin. 670 327"
  },
  "308": {
    "id": "435",
    "code": "435",
    "name": "Department of Anthropology",
    "clgRef": "Department of Anthropology,Dr. Janaki Ammal Campus,Palayad"
  },
  "328": {
    "id": "328",
    "code": "328",
    "name": "Mahatma Gandhi Arts and Science College, Chendayad",
    "clgRef": "Mahatma Gandhi Arts & Science College, Chendayad P.O., Panur"
  },
  "329": {
    "id": "329",
    "code": "329",
    "name": "College of Applied Science (IHRD), Payyannur (Neruvambram)",
    "clgRef": "College of Applied Science, Neruvambaram, payyanur, Pazhayangadi P.O."
  },
  "330": {
    "id": "330",
    "code": "330",
    "name": "Government Brennen College, Thalassery",
    "clgRef": "Government Brennen College, Thalassery, Kannur"
  },
  "331": {
    "id": "331",
    "code": "331",
    "name": "College of Applied Science, Pinarayi",
    "clgRef": "College of Applied Science, Pinarayi, Kannur"
  },
  "332": {
    "id": "332",
    "code": "332",
    "name": "E.K. Nayanar Memorial Govt. College, Elerithattu",
    "clgRef": "E. K. Nayanar Memorial Govt. College, Elerithattu, Nileshwar"
  },
  "333": {
    "id": "333",
    "code": "333",
    "name": "Al-Maquar Arabic College, Nadukani",
    "clgRef": "Al-Maquar Arabic College,Darul Aman, Nadukani,Taliparamba"
  },
  "334": {
    "id": "334",
    "code": "334",
    "name": "AMSTECK Arts and Science College, Kalliassery",
    "clgRef": "AMSTECK Arts & Science College, Kalliassery, Ancham Peedika P.O."
  },
  "335": {
    "id": "335",
    "code": "335",
    "name": "College for Costume & Fashion Designing, under IIHT-Kannur",
    "clgRef": "College for Costume and Fashion Designing under IIHT, Thottada P O, Kannur"
  },
  "337": {
    "id": "337",
    "code": "337",
    "name": "BEJA Model College of Arts & Science",
    "clgRef": "BEJA Model College of Arts & Science ,Sankanamoola,Beja,Nettanige P.O,Mulleria,Kasargod"
  },
  "340": {
    "id": "340",
    "code": "340",
    "name": "Chinmaya Arts and Science College for Women, Chala",
    "clgRef": "Chinmaya Arts & Science College for Women, Govindagiri, Chala"
  },
  "341": {
    "id": "341",
    "code": "341",
    "name": "C.K Nair Arts and Management College, Hosdurg",
    "clgRef": "C.K. Nair Arts & Management College, Padnekat, Kanhangad, Kasaragod"
  },
  "342": {
    "id": "342",
    "code": "342",
    "name": "College of Applied Science, Cheemeni",
    "clgRef": "College of Applied Science, Cheemeni, Cheruvathur"
  },
  "343": {
    "id": "343",
    "code": "343",
    "name": "College of Applied Science, Koothuparamba",
    "clgRef": "College of Applied Science, Kuthuparamba P.O., Kannur"
  },
  "344": {
    "id": "344",
    "code": "344",
    "name": "College of Applied Science, Manjeswaram, Kumbla",
    "clgRef": "College of Applied Science, Manjeswaram, Kumbala"
  },
  "345": {
    "id": "345",
    "code": "345",
    "name": "College of Applied Science, Pattuvam",
    "clgRef": "College of Applied Science,Kayyamthadam,Ariyil P.O,Pattuvam,Taliparamba"
  },
  "346": {
    "id": "346",
    "code": "346",
    "name": "Concord Arts and Science College, Muttannur",
    "clgRef": "Concord Arts & Science College, Muttannur, Kannur"
  },
  "347": {
    "id": "347",
    "code": "347",
    "name": "Co-operative Arts and Science College, Madai",
    "clgRef": "Co-Operative Arts & Science College, Madai P.O., Pazhayangadi R.S."
  },
  "348": {
    "id": "348",
    "code": "348",
    "name": "Darul Irshad Arabic College, Paral",
    "clgRef": "Darul Irshad Arabic College, Paral"
  },
  "349": {
    "id": "349",
    "code": "349",
    "name": "De Paul Arts and Science College, Edathotty",
    "clgRef": "De Paul Arts & Science College, Edathotty, Kakkayangad P.O, Iritty, Kannur."
  },
  "350": {
    "id": "350",
    "code": "350",
    "name": "Deva Matha Arts and Science College, Paisakari",
    "clgRef": "Deva Matha Arts & Science College, Paisakari P.O., Kannur"
  },
  "351": {
    "id": "351",
    "code": "351",
    "name": "Don Bosco Arts and Science College, Angadikadavu",
    "clgRef": "Don Bosco Arts & Science College, Angadikkadavu, Kannur P.O."
  },
  "352": {
    "id": "352",
    "code": "352",
    "name": "Dr. Ambedkar Arts and Science College, Periya",
    "clgRef": "Dr. Ambedkar Arts & Science College, Sreesailam, Periya"
  },
  "353": {
    "id": "353",
    "code": "353",
    "name": "Dr.APJ Abdul Kalam College of Professional Studies ,Ulikkal",
    "clgRef": "Dr. APJ AbdulKalam College of Professional Studies,Ulikkal,Kannur"
  },
  "354": {
    "id": "354",
    "code": "354",
    "name": "E M S Memorial College of Applied Science, Iritty",
    "clgRef": "EMS Memorial College of Applied Science, Vallithode, Iritty, Kannur"
  },
  "355": {
    "id": "355",
    "code": "355",
    "name": "Government Arts and Science College, Kinanoor, Karinthalam",
    "clgRef": "Govt Arts & Science College Kinanoor,Karindalam"
  },
  "357": {
    "id": "357",
    "code": "357",
    "name": "Govt. Arts and Science College, Uduma",
    "clgRef": "Govt. Arts & Science College, Uduma, Pallaram, Kasaragod"
  },
  "358": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "359": {
    "id": "359",
    "code": "359",
    "name": "Govt College, Mananthavady",
    "clgRef": "Govt. College, Mananthavadi,Nalloornad P.O, Wayanad"
  },
  "360": {
    "id": "360",
    "code": "360",
    "name": "Govt. College, Peringome",
    "clgRef": "Govt. College Peringome, Peringome P.O., Payyannur, Kannur"
  },
  "361": {
    "id": "361",
    "code": "361",
    "name": "Kodiyeri Balakrishnan Memorial Government College Thalassery",
    "clgRef": "Kodiyeri Balakrishnan Memorial Govt College, Thalassery, Chokli"
  },
  "363": {
    "id": "363",
    "code": "363",
    "name": "Gurudev Arts and Science College, Mathil",
    "clgRef": "Gurudev Arts & Science College, Mathil, Mathil P.O., Payyanur, Kannur"
  },
  "366": {
    "id": "366",
    "code": "366",
    "name": "Kerala Institute Of Hospitality Management ,Thalassery",
    "clgRef": "Kerala Institute of Hospitality Management update the data"
  },
  "367": {
    "id": "367",
    "code": "367",
    "name": "Khansa Women's College for Advanced Studies, Kumbla, Kasargod",
    "clgRef": "Khansa Women's College for Advanced Studies, Milekallu, Kumbla"
  },
  "368": {
    "id": "368",
    "code": "368",
    "name": "K.M.M Govt Women's College, Kannur",
    "clgRef": "K.M.M. Govt. Women's College, Kannur"
  },
  "369": {
    "id": "369",
    "code": "369",
    "name": "Kuniya College of Arts & Science, Kuniya, Kasaragod",
    "clgRef": "Kuniya College of Arts & Science, Kuniya, Periya, Kasaragod"
  },
  "370": {
    "id": "370",
    "code": "370",
    "name": "Lasya College of Fine Arts,Pilathara",
    "clgRef": "Lasya College of Fine Arts"
  },
  "372": {
    "id": "372",
    "code": "372",
    "name": "Mahatma Gandhi College, Iritty",
    "clgRef": "Mahatma Gandhi College, Iritty, Keezhur P.O., Kannur"
  },
  "374": {
    "id": "374",
    "code": "374",
    "name": "Malabar Islamic Complex Arts and Science College, Thekkil",
    "clgRef": "Malabar Islamic Complex-Arts & Science College, Mahinabad, Thekkil"
  },
  "375": {
    "id": "375",
    "code": "375",
    "name": "Malik Dinar College of Graduate Studies, Seethangoli",
    "clgRef": "Malik Dinar College of Graduate Studies, Seethangoli"
  },
  "376": {
    "id": "376",
    "code": "376",
    "name": "Mar Thoma College for the Hearing Impaired, Cherkala",
    "clgRef": "Marthoma College for the Hearing Impaired, Cherkala, Kasargod"
  },
  "378": {
    "id": "378",
    "code": "378",
    "name": "Mary Matha Arts and Science College, Mananthavady",
    "clgRef": "Mary Matha Arts & Science College, Vemom P.O., Mananthavady, Waynad"
  },
  "379": {
    "id": "379",
    "code": "379",
    "name": "M.E.S. College, Naravoor",
    "clgRef": "M.E.S.College, Naravoor South, Kuthuparamba P.O., Kannur"
  },
  "380": {
    "id": "380",
    "code": "380",
    "name": "MM Knowledge Arts and Science College, Thaliparamba",
    "clgRef": "MM Knowledge Arts & Science College, Thaliparamba, Kannur"
  },
  "382": {
    "id": "382",
    "code": "382",
    "name": "Morazha Co-op Arts and Science College, Morazha",
    "clgRef": "Morazha Co-operative Arts & Science College, Morazha P.O., Kannur"
  },
  "384": {
    "id": "384",
    "code": "384",
    "name": "MVR Institute of Life Science & Research Studies",
    "clgRef": "MVR Institute of Life Science & Research Studies, Parassinikadavu, Kannur"
  },
  "385": {
    "id": "385",
    "code": "385",
    "name": "Naher Arts and Science College, Kanhirode",
    "clgRef": "NAHER Arts & Science College, Kanhirode, Kannur"
  },
  "386": {
    "id": "386",
    "code": "386",
    "name": "Nalanda College of Arts and Science, Perla, Kasargod",
    "clgRef": "Nalanda College of Arts & Science, Perla P.O, Kasaragod"
  },
  "387": {
    "id": "387",
    "code": "387",
    "name": "N.A.M College, Kallikandy",
    "clgRef": "N.A.M. College, Kallikandy, Thuvakunnu P.O., Kannur"
  },
  "388": {
    "id": "388",
    "code": "388",
    "name": "Navajyothi College, Cherupuzha",
    "clgRef": "Navajyothi College, Cherupuzha, Chunda P.O., Kannur"
  },
  "389": {
    "id": "389",
    "code": "389",
    "name": "Nehru Arts and Science College, Kanhangad",
    "clgRef": "Nehru Arts and Science College, Kanhangad, Kasaragod"
  },
  "390": {
    "id": "390",
    "code": "390",
    "name": "NEST Institute of Humanities and Basic Sciences, Karivellur",
    "clgRef": "NEST Institute of Humanities and Basic Sciences, Karivellur, Kannur"
  },
  "392": {
    "id": "392",
    "code": "392",
    "name": "Nirmalagiri College of Advanced Studies, Kuthuparamba",
    "clgRef": "Nirmalagiri College of Advanced Studies, Nirmalagiri , Kuthuparamba"
  },
  "393": {
    "id": "393",
    "code": "393",
    "name": "Nusrathul Islam Arabic College, Kadavathur",
    "clgRef": "NIA College, Kadavathur, Kannur"
  },
  "395": {
    "id": "395",
    "code": "395",
    "name": "Payyannur College, Payyannur",
    "clgRef": "Payyannur College, Payyannur P, O., Edat, Kannur"
  },
  "397": {
    "id": "397",
    "code": "397",
    "name": "Peoples Co-operative Arts and Science College, Munnad",
    "clgRef": "People's Co-operative Arts & Science College, Munnad, Chengala"
  },
  "398": {
    "id": "398",
    "code": "398",
    "name": "Pilathara Co-op Arts and Science College",
    "clgRef": "Pilathara Co-op Arts & Science College, Pazhichiyil, Nareekamvalli P.O."
  },
  "399": {
    "id": "399",
    "code": "399",
    "name": "P.K.K.M. College of Applied Science ,Mananthavady",
    "clgRef": "P.K.K.M. College of Applied Science, Mananthavady"
  },
  "401": {
    "id": "401",
    "code": "401",
    "name": "Sa-Adiya Arabic College, Deli",
    "clgRef": "Sa-Adiya Arabic College, Deli, P.O. Kalanad, Kasaragod"
  },
  "402": {
    "id": "402",
    "code": "402",
    "name": "Sa-A-Diya Arts and Science College, Koliyadukkam",
    "clgRef": "Sa-A-Diya Arts & Science College, Koliyadukkam, Kalanad"
  },
  "403": {
    "id": "403",
    "code": "403",
    "name": "Sanatana Arts and Science College, Kanhangad",
    "clgRef": "Sanatana Arts & Science College, Kottappara, Kanhangad,Kasaragod"
  },
  "404": {
    "id": "404",
    "code": "404",
    "name": "S.E.S College, Sreekandapuram",
    "clgRef": "SES College, Sreekandapuram, Kannur"
  },
  "405": {
    "id": "405",
    "code": "405",
    "name": "Sharaf Arts and Science College, Padne",
    "clgRef": "Sharaf Arts & Science College, Padanne, Kasargod"
  },
  "406": {
    "id": "406",
    "code": "406",
    "name": "SIBGA Institute of Advanced Studies, Irikkur",
    "clgRef": "Sibga Institute of Advanced Studies,Kalliad P.O.,Irikkur, Kannur"
  },
  "407": {
    "id": "407",
    "code": "407",
    "name": "Sir Syed College,Taliparamba",
    "clgRef": "Sir Syed College, Taliparamba, Kannur"
  },
  "410": {
    "id": "410",
    "code": "410",
    "name": "Sree Narayana College of Management Studies, Periya",
    "clgRef": "Sree Narayana College of Management Studies Periya,Haripuram"
  },
  "411": {
    "id": "411",
    "code": "411",
    "name": "Sree Narayana College,Thottada",
    "clgRef": "Sree Narayana College, Kannur"
  },
  "412": {
    "id": "412",
    "code": "412",
    "name": "Sree Narayana Guru College of Advanced Studies, Thottada",
    "clgRef": "Sree Narayana Guru College of Advanced Studies, Thottada, Kannur"
  },
  "413": {
    "id": "413",
    "code": "413",
    "name": "Sree Narayana Guru College of Arts and Science, Iritty",
    "clgRef": "Sree Narayana Guru College of Arts & Science, Iritty, Kannur"
  },
  "416": {
    "id": "416",
    "code": "416",
    "name": "St. Mary's Arts & Science College, Cherupanathady",
    "clgRef": "St.Mary's Arts & Science College,cherupanathady,Panathady P.O,Rajapuram Via,Kasargod"
  },
  "417": {
    "id": "417",
    "code": "417",
    "name": "St. Mary's College, Bela",
    "clgRef": "St. Mary's College, Bela, Kasargod"
  },
  "418": {
    "id": "418",
    "code": "418",
    "name": "St. Pius X College, Rajapuram",
    "clgRef": "St. Pius X College, Rajapuram, Kasaragod"
  },
  "419": {
    "id": "419",
    "code": "419",
    "name": "Sunrise College of Advanced Studies, Kuttur, Mathamangalam",
    "clgRef": "SUNRISE COLLEGE OF ADVANCED STUDIES, KUTTUR, P.O. KUTTOOR,MATHAMANGALAM(VIA), KANNUR,PIN 670306"
  },
  "420": {
    "id": "420",
    "code": "420",
    "name": "Taliparamba Arts and Science College, Kanhirangad",
    "clgRef": "Taliparamba Arts & Science College, Kanhirangad P.O., Taliparamba"
  },
  "421": {
    "id": "421",
    "code": "421",
    "name": "Tellicherry Institute of Advanced Studies",
    "clgRef": "Tellicherry Institute of Advanced Studies,Kundoormala, West Ponniam PO,Thalassery"
  },
  "422": {
    "id": "422",
    "code": "422",
    "name": "Thanbeehul Islam Women's College, Naimarmoola",
    "clgRef": "Thanbeehul Islam Womens College, Kasargod"
  },
  "424": {
    "id": "424",
    "code": "424",
    "name": "Wadihuda Institute of Research and Advanced Studies, Vilayancode",
    "clgRef": "Wadihuda Institute of Research and Advanced Studies, Vilayancode"
  },
  "425": {
    "id": "425",
    "code": "425",
    "name": "Wings Arts & Science College, Padanna",
    "clgRef": "Wings Arts & Science College Padanna,Hosdurg,Kasargod"
  },
  "426": {
    "id": "426",
    "code": "426",
    "name": "WMO Imam Gazzali Arts and Science College, Wayanad",
    "clgRef": "WMO Imam Gazzali Arts & Science College, Koolivayal, Panamaram"
  },
  "429": {
    "id": "429",
    "code": "429",
    "name": "Lourde Institute of Science and Technology",
    "clgRef": "Lourde Institute of Science and Technology, Taliparamba"
  },
  "430": {
    "id": "430",
    "code": "430",
    "name": "Department of Information Technology, Mangattuparamba",
    "clgRef": "Jointly conducted by Dept of IT,Mathematics & Statistics,Mangattuparamba Campus, Kannur University Campus P. O, Kannur - 670 567"
  },
  "431": {
    "id": "431",
    "code": "431",
    "name": "School of Physical Education and Sport Sciences, Mangattuparamba",
    "clgRef": "School of Physical Education and  Sports Sciences"
  },
  "432": {
    "id": "432",
    "code": "432",
    "name": "School of Behavioural Sciences, Mangattuparamba",
    "clgRef": "Department of Behavioural Sciences,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567"
  },
  "433": {
    "id": "433",
    "code": "433",
    "name": "Department of Physics, Swami Anandatheertha Campus",
    "clgRef": "Jointly conducted by Dept of Physics & Chemistry,Swami Anandatheertha Campus, Payyannur P.O. Edat,Pin. 670 327"
  },
  "434": {
    "id": "434",
    "code": "434",
    "name": "Department of Commerce and Business Studies",
    "clgRef": "Department of Commerce and Business Studies,DR.P.K.R.M.Campus, Kannur University,Palathadam P.O Nileswaram,Kasargod District,Pin:671314"
  },
  "435": {
    "id": "435",
    "code": "435",
    "name": "Department of Anthropology",
    "clgRef": "Department of Anthropology,Dr. Janaki Ammal Campus,Palayad"
  },
  "department of anthropology": {
    "id": "435",
    "code": "435",
    "name": "Department of Anthropology",
    "clgRef": "Department of Anthropology,Dr. Janaki Ammal Campus,Palayad"
  },
  "departmentofanthropology": {
    "id": "435",
    "code": "435",
    "name": "Department of Anthropology",
    "clgRef": "Department of Anthropology,Dr. Janaki Ammal Campus,Palayad"
  },
  "department of anthropology,dr. janaki ammal campus,palayad": {
    "id": "435",
    "code": "435",
    "name": "Department of Anthropology",
    "clgRef": "Department of Anthropology,Dr. Janaki Ammal Campus,Palayad"
  },
  "departmentofanthropologydrjanakiammalcampuspalayad": {
    "id": "435",
    "code": "435",
    "name": "Department of Anthropology",
    "clgRef": "Department of Anthropology,Dr. Janaki Ammal Campus,Palayad"
  },
  "school of behavioural sciences, mangattuparamba": {
    "id": "432",
    "code": "432",
    "name": "School of Behavioural Sciences, Mangattuparamba",
    "clgRef": "Department of Behavioural Sciences,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567"
  },
  "schoolofbehaviouralsciencesmangattuparamba": {
    "id": "432",
    "code": "432",
    "name": "School of Behavioural Sciences, Mangattuparamba",
    "clgRef": "Department of Behavioural Sciences,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567"
  },
  "department of behavioural sciences,kannur university, mangattuparamba campus,k u campus p.o,pin : 670567": {
    "id": "432",
    "code": "432",
    "name": "School of Behavioural Sciences, Mangattuparamba",
    "clgRef": "Department of Behavioural Sciences,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567"
  },
  "departmentofbehaviouralscienceskannuruniversitymangattuparambacampuskucampuspopin670567": {
    "id": "432",
    "code": "432",
    "name": "School of Behavioural Sciences, Mangattuparamba",
    "clgRef": "Department of Behavioural Sciences,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567"
  },
  "department of commerce and business studies": {
    "id": "434",
    "code": "434",
    "name": "Department of Commerce and Business Studies",
    "clgRef": "Department of Commerce and Business Studies,DR.P.K.R.M.Campus, Kannur University,Palathadam P.O Nileswaram,Kasargod District,Pin:671314"
  },
  "departmentofcommerceandbusinessstudies": {
    "id": "434",
    "code": "434",
    "name": "Department of Commerce and Business Studies",
    "clgRef": "Department of Commerce and Business Studies,DR.P.K.R.M.Campus, Kannur University,Palathadam P.O Nileswaram,Kasargod District,Pin:671314"
  },
  "department of commerce and business studies,dr.p.k.r.m.campus, kannur university,palathadam p.o nileswaram,kasargod district,pin:671314": {
    "id": "434",
    "code": "434",
    "name": "Department of Commerce and Business Studies",
    "clgRef": "Department of Commerce and Business Studies,DR.P.K.R.M.Campus, Kannur University,Palathadam P.O Nileswaram,Kasargod District,Pin:671314"
  },
  "departmentofcommerceandbusinessstudiesdrpkrmcampuskannuruniversitypalathadamponileswaramkasargoddistrictpin671314": {
    "id": "434",
    "code": "434",
    "name": "Department of Commerce and Business Studies",
    "clgRef": "Department of Commerce and Business Studies,DR.P.K.R.M.Campus, Kannur University,Palathadam P.O Nileswaram,Kasargod District,Pin:671314"
  },
  "department of information technology, mangattuparamba": {
    "id": "430",
    "code": "430",
    "name": "Department of Information Technology, Mangattuparamba",
    "clgRef": "Jointly conducted by Dept of IT,Mathematics & Statistics,Mangattuparamba Campus, Kannur University Campus P. O, Kannur - 670 567"
  },
  "departmentofinformationtechnologymangattuparamba": {
    "id": "430",
    "code": "430",
    "name": "Department of Information Technology, Mangattuparamba",
    "clgRef": "Jointly conducted by Dept of IT,Mathematics & Statistics,Mangattuparamba Campus, Kannur University Campus P. O, Kannur - 670 567"
  },
  "jointly conducted by dept of it,mathematics & statistics,mangattuparamba campus, kannur university campus p. o, kannur - 670 567": {
    "id": "430",
    "code": "430",
    "name": "Department of Information Technology, Mangattuparamba",
    "clgRef": "Jointly conducted by Dept of IT,Mathematics & Statistics,Mangattuparamba Campus, Kannur University Campus P. O, Kannur - 670 567"
  },
  "jointlyconductedbydeptofitmathematicsstatisticsmangattuparambacampuskannuruniversitycampuspokannur670567": {
    "id": "430",
    "code": "430",
    "name": "Department of Information Technology, Mangattuparamba",
    "clgRef": "Jointly conducted by Dept of IT,Mathematics & Statistics,Mangattuparamba Campus, Kannur University Campus P. O, Kannur - 670 567"
  },
  "department of physics, swami anandatheertha campus": {
    "id": "433",
    "code": "433",
    "name": "Department of Physics, Swami Anandatheertha Campus",
    "clgRef": "Jointly conducted by Dept of Physics & Chemistry,Swami Anandatheertha Campus, Payyannur P.O. Edat,Pin. 670 327"
  },
  "departmentofphysicsswamianandatheerthacampus": {
    "id": "433",
    "code": "433",
    "name": "Department of Physics, Swami Anandatheertha Campus",
    "clgRef": "Jointly conducted by Dept of Physics & Chemistry,Swami Anandatheertha Campus, Payyannur P.O. Edat,Pin. 670 327"
  },
  "jointly conducted by dept of physics & chemistry,swami anandatheertha campus, payyannur p.o. edat,pin. 670 327": {
    "id": "433",
    "code": "433",
    "name": "Department of Physics, Swami Anandatheertha Campus",
    "clgRef": "Jointly conducted by Dept of Physics & Chemistry,Swami Anandatheertha Campus, Payyannur P.O. Edat,Pin. 670 327"
  },
  "jointlyconductedbydeptofphysicschemistryswamianandatheerthacampuspayyannurpoedatpin670327": {
    "id": "433",
    "code": "433",
    "name": "Department of Physics, Swami Anandatheertha Campus",
    "clgRef": "Jointly conducted by Dept of Physics & Chemistry,Swami Anandatheertha Campus, Payyannur P.O. Edat,Pin. 670 327"
  },
  "department of economics": {
    "id": "131",
    "code": "131",
    "name": "Department of Economics",
    "clgRef": "Department of Economics,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567"
  },
  "departmentofeconomics": {
    "id": "131",
    "code": "131",
    "name": "Department of Economics",
    "clgRef": "Department of Economics,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567"
  },
  "department of economics,kannur university, mangattuparamba campus,k u campus p.o,pin : 670567": {
    "id": "131",
    "code": "131",
    "name": "Department of Economics",
    "clgRef": "Department of Economics,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567"
  },
  "departmentofeconomicskannuruniversitymangattuparambacampuskucampuspopin670567": {
    "id": "131",
    "code": "131",
    "name": "Department of Economics",
    "clgRef": "Department of Economics,Kannur University, Mangattuparamba Campus,K U Campus P.O,Pin : 670567"
  },
  "department of geography": {
    "id": "125",
    "code": "125",
    "name": "Department of Geography",
    "clgRef": "Department of Geography,Swami Anandatheertha Campus, Payyannur P.O. Edat, Pin. 670 327"
  },
  "departmentofgeography": {
    "id": "125",
    "code": "125",
    "name": "Department of Geography",
    "clgRef": "Department of Geography,Swami Anandatheertha Campus, Payyannur P.O. Edat, Pin. 670 327"
  },
  "department of geography,swami anandatheertha campus, payyannur p.o. edat, pin. 670 327": {
    "id": "125",
    "code": "125",
    "name": "Department of Geography",
    "clgRef": "Department of Geography,Swami Anandatheertha Campus, Payyannur P.O. Edat, Pin. 670 327"
  },
  "departmentofgeographyswamianandatheerthacampuspayyannurpoedatpin670327": {
    "id": "125",
    "code": "125",
    "name": "Department of Geography",
    "clgRef": "Department of Geography,Swami Anandatheertha Campus, Payyannur P.O. Edat, Pin. 670 327"
  },
  "department of management studies": {
    "id": "133",
    "code": "133",
    "name": "Department of Management Studies",
    "clgRef": "Department of Management Studies,Thavakkara Campus,Thavakkara,pin:670002"
  },
  "departmentofmanagementstudies": {
    "id": "133",
    "code": "133",
    "name": "Department of Management Studies",
    "clgRef": "Department of Management Studies,Thavakkara Campus,Thavakkara,pin:670002"
  },
  "department of management studies,thavakkara campus,thavakkara,pin:670002": {
    "id": "133",
    "code": "133",
    "name": "Department of Management Studies",
    "clgRef": "Department of Management Studies,Thavakkara Campus,Thavakkara,pin:670002"
  },
  "departmentofmanagementstudiesthavakkaracampusthavakkarapin670002": {
    "id": "133",
    "code": "133",
    "name": "Department of Management Studies",
    "clgRef": "Department of Management Studies,Thavakkara Campus,Thavakkara,pin:670002"
  },
  "department of environmental studies": {
    "id": "128",
    "code": "128",
    "name": "Department of Environmental Studies",
    "clgRef": "Department of Environmental Science,Kannur University, Mangattuparamba Campus K U Campus P.O,Kannur,"
  },
  "departmentofenvironmentalstudies": {
    "id": "128",
    "code": "128",
    "name": "Department of Environmental Studies",
    "clgRef": "Department of Environmental Science,Kannur University, Mangattuparamba Campus K U Campus P.O,Kannur,"
  },
  "department of environmental science,kannur university, mangattuparamba campus k u campus p.o,kannur,": {
    "id": "128",
    "code": "128",
    "name": "Department of Environmental Studies",
    "clgRef": "Department of Environmental Science,Kannur University, Mangattuparamba Campus K U Campus P.O,Kannur,"
  },
  "departmentofenvironmentalsciencekannuruniversitymangattuparambacampuskucampuspokannur": {
    "id": "128",
    "code": "128",
    "name": "Department of Environmental Studies",
    "clgRef": "Department of Environmental Science,Kannur University, Mangattuparamba Campus K U Campus P.O,Kannur,"
  },
  "department of history": {
    "id": "124",
    "code": "124",
    "name": "Department of History",
    "clgRef": "Department of History,Kannur University, Thalassery Campus,Palayad P.O"
  },
  "departmentofhistory": {
    "id": "124",
    "code": "124",
    "name": "Department of History",
    "clgRef": "Department of History,Kannur University, Thalassery Campus,Palayad P.O"
  },
  "department of history,kannur university, thalassery campus,palayad p.o": {
    "id": "124",
    "code": "124",
    "name": "Department of History",
    "clgRef": "Department of History,Kannur University, Thalassery Campus,Palayad P.O"
  },
  "departmentofhistorykannuruniversitythalasserycampuspalayadpo": {
    "id": "124",
    "code": "124",
    "name": "Department of History",
    "clgRef": "Department of History,Kannur University, Thalassery Campus,Palayad P.O"
  },
  "department of studies in english": {
    "id": "130",
    "code": "130",
    "name": "Department of Studies in English",
    "clgRef": "Department of English,Dr. Janaki Ammal Campus,Palayad,Thalassery,Pin : 670661"
  },
  "departmentofstudiesinenglish": {
    "id": "130",
    "code": "130",
    "name": "Department of Studies in English",
    "clgRef": "Department of English,Dr. Janaki Ammal Campus,Palayad,Thalassery,Pin : 670661"
  },
  "department of english,dr. janaki ammal campus,palayad,thalassery,pin : 670661": {
    "id": "130",
    "code": "130",
    "name": "Department of Studies in English",
    "clgRef": "Department of English,Dr. Janaki Ammal Campus,Palayad,Thalassery,Pin : 670661"
  },
  "departmentofenglishdrjanakiammalcampuspalayadthalasserypin670661": {
    "id": "130",
    "code": "130",
    "name": "Department of Studies in English",
    "clgRef": "Department of English,Dr. Janaki Ammal Campus,Palayad,Thalassery,Pin : 670661"
  },
  "department of mathematical sciences": {
    "id": "129",
    "code": "129",
    "name": "Department of Mathematical Sciences",
    "clgRef": "Jointly Conducted by Statistical Sciences and Mathematical Sciences,Mangattuparamba Campus,Kannur University Campus P. O, Kannur - 670 567"
  },
  "departmentofmathematicalsciences": {
    "id": "129",
    "code": "129",
    "name": "Department of Mathematical Sciences",
    "clgRef": "Jointly Conducted by Statistical Sciences and Mathematical Sciences,Mangattuparamba Campus,Kannur University Campus P. O, Kannur - 670 567"
  },
  "jointly conducted by statistical sciences and mathematical sciences,mangattuparamba campus,kannur university campus p. o, kannur - 670 567": {
    "id": "129",
    "code": "129",
    "name": "Department of Mathematical Sciences",
    "clgRef": "Jointly Conducted by Statistical Sciences and Mathematical Sciences,Mangattuparamba Campus,Kannur University Campus P. O, Kannur - 670 567"
  },
  "jointlyconductedbystatisticalsciencesandmathematicalsciencesmangattuparambacampuskannuruniversitycampuspokannur670567": {
    "id": "129",
    "code": "129",
    "name": "Department of Mathematical Sciences",
    "clgRef": "Jointly Conducted by Statistical Sciences and Mathematical Sciences,Mangattuparamba Campus,Kannur University Campus P. O, Kannur - 670 567"
  },
  "it education centre": {
    "id": "132",
    "code": "132",
    "name": "IT Education Centre",
    "clgRef": "Information Technology Education Center Palayad,Dr. Janaki Ammal Campus,Palayad,Thalassery,Pin : 670"
  },
  "iteducationcentre": {
    "id": "132",
    "code": "132",
    "name": "IT Education Centre",
    "clgRef": "Information Technology Education Center Palayad,Dr. Janaki Ammal Campus,Palayad,Thalassery,Pin : 670"
  },
  "information technology education center palayad,dr. janaki ammal campus,palayad,thalassery,pin : 670": {
    "id": "132",
    "code": "132",
    "name": "IT Education Centre",
    "clgRef": "Information Technology Education Center Palayad,Dr. Janaki Ammal Campus,Palayad,Thalassery,Pin : 670"
  },
  "informationtechnologyeducationcenterpalayaddrjanakiammalcampuspalayadthalasserypin670": {
    "id": "132",
    "code": "132",
    "name": "IT Education Centre",
    "clgRef": "Information Technology Education Center Palayad,Dr. Janaki Ammal Campus,Palayad,Thalassery,Pin : 670"
  },
  "department of music": {
    "id": "127",
    "code": "127",
    "name": "Department of Music",
    "clgRef": "Department of Music"
  },
  "departmentofmusic": {
    "id": "127",
    "code": "127",
    "name": "Department of Music",
    "clgRef": "Department of Music"
  },
  "school of physical education and sport sciences, mangattuparamba": {
    "id": "431",
    "code": "431",
    "name": "School of Physical Education and Sport Sciences, Mangattuparamba",
    "clgRef": "School of Physical Education and  Sports Sciences"
  },
  "schoolofphysicaleducationandsportsciencesmangattuparamba": {
    "id": "431",
    "code": "431",
    "name": "School of Physical Education and Sport Sciences, Mangattuparamba",
    "clgRef": "School of Physical Education and  Sports Sciences"
  },
  "school of physical education and  sports sciences": {
    "id": "431",
    "code": "431",
    "name": "School of Physical Education and Sport Sciences, Mangattuparamba",
    "clgRef": "School of Physical Education and  Sports Sciences"
  },
  "schoolofphysicaleducationandsportssciences": {
    "id": "431",
    "code": "431",
    "name": "School of Physical Education and Sport Sciences, Mangattuparamba",
    "clgRef": "School of Physical Education and  Sports Sciences"
  },
  "darul irshad arabic college, paral": {
    "id": "348",
    "code": "348",
    "name": "Darul Irshad Arabic College, Paral",
    "clgRef": "Darul Irshad Arabic College, Paral"
  },
  "darulirshadarabiccollegeparal": {
    "id": "348",
    "code": "348",
    "name": "Darul Irshad Arabic College, Paral",
    "clgRef": "Darul Irshad Arabic College, Paral"
  },
  "govt college, mananthavady": {
    "id": "359",
    "code": "359",
    "name": "Govt College, Mananthavady",
    "clgRef": "Govt. College, Mananthavadi,Nalloornad P.O, Wayanad"
  },
  "govtcollegemananthavady": {
    "id": "359",
    "code": "359",
    "name": "Govt College, Mananthavady",
    "clgRef": "Govt. College, Mananthavadi,Nalloornad P.O, Wayanad"
  },
  "govt. college mananthavady, wayanad": {
    "id": "359",
    "code": "359",
    "name": "Govt College, Mananthavady",
    "clgRef": "Govt. College, Mananthavadi,Nalloornad P.O, Wayanad"
  },
  "govtcollegemananthavadywayanad": {
    "id": "359",
    "code": "359",
    "name": "Govt College, Mananthavady",
    "clgRef": "Govt. College, Mananthavadi,Nalloornad P.O, Wayanad"
  },
  "nusrathul islam arabic college, kadavathur": {
    "id": "393",
    "code": "393",
    "name": "Nusrathul Islam Arabic College, Kadavathur",
    "clgRef": "NIA College, Kadavathur, Kannur"
  },
  "nusrathulislamarabiccollegekadavathur": {
    "id": "393",
    "code": "393",
    "name": "Nusrathul Islam Arabic College, Kadavathur",
    "clgRef": "NIA College, Kadavathur, Kannur"
  },
  "nia college, kadavathur, kannur": {
    "id": "393",
    "code": "393",
    "name": "Nusrathul Islam Arabic College, Kadavathur",
    "clgRef": "NIA College, Kadavathur, Kannur"
  },
  "niacollegekadavathurkannur": {
    "id": "393",
    "code": "393",
    "name": "Nusrathul Islam Arabic College, Kadavathur",
    "clgRef": "NIA College, Kadavathur, Kannur"
  },
  "al-maquar arabic college, nadukani": {
    "id": "333",
    "code": "333",
    "name": "Al-Maquar Arabic College, Nadukani",
    "clgRef": "Al-Maquar Arabic College,Darul Aman, Nadukani,Taliparamba"
  },
  "almaquararabiccollegenadukani": {
    "id": "333",
    "code": "333",
    "name": "Al-Maquar Arabic College, Nadukani",
    "clgRef": "Al-Maquar Arabic College,Darul Aman, Nadukani,Taliparamba"
  },
  "al-maquar arabic college,darul aman, nadukani,taliparamba": {
    "id": "333",
    "code": "333",
    "name": "Al-Maquar Arabic College, Nadukani",
    "clgRef": "Al-Maquar Arabic College,Darul Aman, Nadukani,Taliparamba"
  },
  "almaquararabiccollegedarulamannadukanitaliparamba": {
    "id": "333",
    "code": "333",
    "name": "Al-Maquar Arabic College, Nadukani",
    "clgRef": "Al-Maquar Arabic College,Darul Aman, Nadukani,Taliparamba"
  },
  "thanbeehul islam women's college, naimarmoola": {
    "id": "422",
    "code": "422",
    "name": "Thanbeehul Islam Women's College, Naimarmoola",
    "clgRef": "Thanbeehul Islam Womens College, Kasargod"
  },
  "thanbeehulislamwomenscollegenaimarmoola": {
    "id": "422",
    "code": "422",
    "name": "Thanbeehul Islam Women's College, Naimarmoola",
    "clgRef": "Thanbeehul Islam Womens College, Kasargod"
  },
  "thanbeehul islam womens college, kasargod": {
    "id": "422",
    "code": "422",
    "name": "Thanbeehul Islam Women's College, Naimarmoola",
    "clgRef": "Thanbeehul Islam Womens College, Kasargod"
  },
  "thanbeehulislamwomenscollegekasargod": {
    "id": "422",
    "code": "422",
    "name": "Thanbeehul Islam Women's College, Naimarmoola",
    "clgRef": "Thanbeehul Islam Womens College, Kasargod"
  },
  "sa-adiya arabic college, deli": {
    "id": "401",
    "code": "401",
    "name": "Sa-Adiya Arabic College, Deli",
    "clgRef": "Sa-Adiya Arabic College, Deli, P.O. Kalanad, Kasaragod"
  },
  "saadiyaarabiccollegedeli": {
    "id": "401",
    "code": "401",
    "name": "Sa-Adiya Arabic College, Deli",
    "clgRef": "Sa-Adiya Arabic College, Deli, P.O. Kalanad, Kasaragod"
  },
  "sa-adiya arabic college, deli, p.o. kalanad, kasaragod": {
    "id": "401",
    "code": "401",
    "name": "Sa-Adiya Arabic College, Deli",
    "clgRef": "Sa-Adiya Arabic College, Deli, P.O. Kalanad, Kasaragod"
  },
  "saadiyaarabiccollegedelipokalanadkasaragod": {
    "id": "401",
    "code": "401",
    "name": "Sa-Adiya Arabic College, Deli",
    "clgRef": "Sa-Adiya Arabic College, Deli, P.O. Kalanad, Kasaragod"
  },
  "kodiyeri balakrishnan memorial government college thalassery": {
    "id": "361",
    "code": "361",
    "name": "Kodiyeri Balakrishnan Memorial Government College Thalassery",
    "clgRef": "Kodiyeri Balakrishnan Memorial Govt College, Thalassery, Chokli"
  },
  "kodiyeribalakrishnanmemorialgovernmentcollegethalassery": {
    "id": "361",
    "code": "361",
    "name": "Kodiyeri Balakrishnan Memorial Government College Thalassery",
    "clgRef": "Kodiyeri Balakrishnan Memorial Govt College, Thalassery, Chokli"
  },
  "kodiyeri balakrishnan memorial govt college, thalassery, chokli": {
    "id": "361",
    "code": "361",
    "name": "Kodiyeri Balakrishnan Memorial Government College Thalassery",
    "clgRef": "Kodiyeri Balakrishnan Memorial Govt College, Thalassery, Chokli"
  },
  "kodiyeribalakrishnanmemorialgovtcollegethalasserychokli": {
    "id": "361",
    "code": "361",
    "name": "Kodiyeri Balakrishnan Memorial Government College Thalassery",
    "clgRef": "Kodiyeri Balakrishnan Memorial Govt College, Thalassery, Chokli"
  },
  "government brennen college, thalassery": {
    "id": "330",
    "code": "330",
    "name": "Government Brennen College, Thalassery",
    "clgRef": "Government Brennen College, Thalassery, Kannur"
  },
  "governmentbrennencollegethalassery": {
    "id": "330",
    "code": "330",
    "name": "Government Brennen College, Thalassery",
    "clgRef": "Government Brennen College, Thalassery, Kannur"
  },
  "government brennen college, thalassery, kannur": {
    "id": "330",
    "code": "330",
    "name": "Government Brennen College, Thalassery",
    "clgRef": "Government Brennen College, Thalassery, Kannur"
  },
  "governmentbrennencollegethalasserykannur": {
    "id": "330",
    "code": "330",
    "name": "Government Brennen College, Thalassery",
    "clgRef": "Government Brennen College, Thalassery, Kannur"
  },
  "sir syed college,taliparamba": {
    "id": "407",
    "code": "407",
    "name": "Sir Syed College,Taliparamba",
    "clgRef": "Sir Syed College, Taliparamba, Kannur"
  },
  "sirsyedcollegetaliparamba": {
    "id": "407",
    "code": "407",
    "name": "Sir Syed College,Taliparamba",
    "clgRef": "Sir Syed College, Taliparamba, Kannur"
  },
  "sir syed college, taliparamba, kannur": {
    "id": "407",
    "code": "407",
    "name": "Sir Syed College,Taliparamba",
    "clgRef": "Sir Syed College, Taliparamba, Kannur"
  },
  "sirsyedcollegetaliparambakannur": {
    "id": "407",
    "code": "407",
    "name": "Sir Syed College,Taliparamba",
    "clgRef": "Sir Syed College, Taliparamba, Kannur"
  },
  "govt college kasargod, kasargod": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "govtcollegekasargodkasargod": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "kuniya college of arts & science, kuniya, kasaragod": {
    "id": "369",
    "code": "369",
    "name": "Kuniya College of Arts & Science, Kuniya, Kasaragod",
    "clgRef": "Kuniya College of Arts & Science, Kuniya, Periya, Kasaragod"
  },
  "kuniyacollegeofartssciencekuniyakasaragod": {
    "id": "369",
    "code": "369",
    "name": "Kuniya College of Arts & Science, Kuniya, Kasaragod",
    "clgRef": "Kuniya College of Arts & Science, Kuniya, Periya, Kasaragod"
  },
  "kuniya college of arts & science, kuniya, periya, kasaragod": {
    "id": "369",
    "code": "369",
    "name": "Kuniya College of Arts & Science, Kuniya, Kasaragod",
    "clgRef": "Kuniya College of Arts & Science, Kuniya, Periya, Kasaragod"
  },
  "kuniyacollegeofartssciencekuniyaperiyakasaragod": {
    "id": "369",
    "code": "369",
    "name": "Kuniya College of Arts & Science, Kuniya, Kasaragod",
    "clgRef": "Kuniya College of Arts & Science, Kuniya, Periya, Kasaragod"
  },
  "lasya college of fine arts,pilathara": {
    "id": "370",
    "code": "370",
    "name": "Lasya College of Fine Arts,Pilathara",
    "clgRef": "Lasya College of Fine Arts"
  },
  "lasyacollegeoffineartspilathara": {
    "id": "370",
    "code": "370",
    "name": "Lasya College of Fine Arts,Pilathara",
    "clgRef": "Lasya College of Fine Arts"
  },
  "lasya college of fine arts": {
    "id": "370",
    "code": "370",
    "name": "Lasya College of Fine Arts,Pilathara",
    "clgRef": "Lasya College of Fine Arts"
  },
  "lasyacollegeoffinearts": {
    "id": "370",
    "code": "370",
    "name": "Lasya College of Fine Arts,Pilathara",
    "clgRef": "Lasya College of Fine Arts"
  },
  "st. pius x college, rajapuram": {
    "id": "418",
    "code": "418",
    "name": "St. Pius X College, Rajapuram",
    "clgRef": "St. Pius X College, Rajapuram, Kasaragod"
  },
  "stpiusxcollegerajapuram": {
    "id": "418",
    "code": "418",
    "name": "St. Pius X College, Rajapuram",
    "clgRef": "St. Pius X College, Rajapuram, Kasaragod"
  },
  "st. pius x college, rajapuram, kanhangad": {
    "id": "418",
    "code": "418",
    "name": "St. Pius X College, Rajapuram",
    "clgRef": "St. Pius X College, Rajapuram, Kanhangad"
  },
  "stpiusxcollegerajapuramkanhangad": {
    "id": "418",
    "code": "418",
    "name": "St. Pius X College, Rajapuram",
    "clgRef": "St. Pius X College, Rajapuram, Kanhangad"
  },
  "govt. college, mananthavadi,nalloornad p.o, wayanad": {
    "id": "359",
    "code": "359",
    "name": "Govt College, Mananthavady",
    "clgRef": "Govt. College, Mananthavadi,Nalloornad P.O, Wayanad"
  },
  "govtcollegemananthavadinalloornadpowayanad": {
    "id": "359",
    "code": "359",
    "name": "Govt College, Mananthavady",
    "clgRef": "Govt. College, Mananthavadi,Nalloornad P.O, Wayanad"
  },
  "malabar islamic complex arts and science college, thekkil": {
    "id": "374",
    "code": "374",
    "name": "Malabar Islamic Complex Arts and Science College, Thekkil",
    "clgRef": "Malabar Islamic Complex-Arts & Science College, Mahinabad, Thekkil"
  },
  "malabarislamiccomplexartsandsciencecollegethekkil": {
    "id": "374",
    "code": "374",
    "name": "Malabar Islamic Complex Arts and Science College, Thekkil",
    "clgRef": "Malabar Islamic Complex-Arts & Science College, Mahinabad, Thekkil"
  },
  "malabar islamic complex-arts & science college, mahinabad, thekkil": {
    "id": "374",
    "code": "374",
    "name": "Malabar Islamic Complex Arts and Science College, Thekkil",
    "clgRef": "Malabar Islamic Complex-Arts & Science College, Mahinabad, Thekkil"
  },
  "malabarislamiccomplexartssciencecollegemahinabadthekkil": {
    "id": "374",
    "code": "374",
    "name": "Malabar Islamic Complex Arts and Science College, Thekkil",
    "clgRef": "Malabar Islamic Complex-Arts & Science College, Mahinabad, Thekkil"
  },
  "k.m.m govt women's college, kannur": {
    "id": "368",
    "code": "368",
    "name": "K.M.M Govt Women's College, Kannur",
    "clgRef": "K.M.M. Govt. Women's College, Kannur"
  },
  "kmmgovtwomenscollegekannur": {
    "id": "368",
    "code": "368",
    "name": "K.M.M Govt Women's College, Kannur",
    "clgRef": "K.M.M. Govt. Women's College, Kannur"
  },
  "k.m.m. govt. women’s college,pallikkunnu, kannur": {
    "id": "368",
    "code": "368",
    "name": "K.M.M Govt Women's College, Kannur",
    "clgRef": "K.M.M. Govt. Women’s College,Pallikkunnu, Kannur"
  },
  "kmmgovtwomenscollegepallikkunnukannur": {
    "id": "368",
    "code": "368",
    "name": "K.M.M Govt Women's College, Kannur",
    "clgRef": "K.M.M. Govt. Women’s College,Pallikkunnu, Kannur"
  },
  "k.m.m. govt. women's college, kannur": {
    "id": "368",
    "code": "368",
    "name": "K.M.M Govt Women's College, Kannur",
    "clgRef": "K.M.M. Govt. Women's College, Kannur"
  },
  "payyannur college, payyannur": {
    "id": "395",
    "code": "395",
    "name": "Payyannur College, Payyannur",
    "clgRef": "Payyannur College, Payyannur P, O., Edat, Kannur"
  },
  "payyannurcollegepayyannur": {
    "id": "395",
    "code": "395",
    "name": "Payyannur College, Payyannur",
    "clgRef": "Payyannur College, Payyannur P, O., Edat, Kannur"
  },
  "payyannur college, payyannur p, o., edat, kannur": {
    "id": "395",
    "code": "395",
    "name": "Payyannur College, Payyannur",
    "clgRef": "Payyannur College, Payyannur P, O., Edat, Kannur"
  },
  "payyannurcollegepayyannurpoedatkannur": {
    "id": "395",
    "code": "395",
    "name": "Payyannur College, Payyannur",
    "clgRef": "Payyannur College, Payyannur P, O., Edat, Kannur"
  },
  "sree narayana college,thottada": {
    "id": "411",
    "code": "411",
    "name": "Sree Narayana College,Thottada",
    "clgRef": "Sree Narayana College, Kannur"
  },
  "sreenarayanacollegethottada": {
    "id": "411",
    "code": "411",
    "name": "Sree Narayana College,Thottada",
    "clgRef": "Sree Narayana College, Kannur"
  },
  "sree narayana college, kannur": {
    "id": "411",
    "code": "411",
    "name": "Sree Narayana College,Thottada",
    "clgRef": "Sree Narayana College, Kannur"
  },
  "sreenarayanacollegekannur": {
    "id": "411",
    "code": "411",
    "name": "Sree Narayana College,Thottada",
    "clgRef": "Sree Narayana College, Kannur"
  },
  "nalanda college of arts and science, perla, kasargod": {
    "id": "386",
    "code": "386",
    "name": "Nalanda College of Arts and Science, Perla, Kasargod",
    "clgRef": "Nalanda College of Arts & Science, Perla P.O, Kasaragod"
  },
  "nalandacollegeofartsandscienceperlakasargod": {
    "id": "386",
    "code": "386",
    "name": "Nalanda College of Arts and Science, Perla, Kasargod",
    "clgRef": "Nalanda College of Arts & Science, Perla P.O, Kasaragod"
  },
  "nalanda college of arts & science, perla p.o, kasaragod": {
    "id": "386",
    "code": "386",
    "name": "Nalanda College of Arts and Science, Perla, Kasargod",
    "clgRef": "Nalanda College of Arts & Science, Perla P.O, Kasaragod"
  },
  "nalandacollegeofartsscienceperlapokasaragod": {
    "id": "386",
    "code": "386",
    "name": "Nalanda College of Arts and Science, Perla, Kasargod",
    "clgRef": "Nalanda College of Arts & Science, Perla P.O, Kasaragod"
  },
  "nehru arts and science college, kanhangad": {
    "id": "389",
    "code": "389",
    "name": "Nehru Arts and Science College, Kanhangad",
    "clgRef": "Nehru Arts and Science College, Kanhangad, Kasaragod"
  },
  "nehruartsandsciencecollegekanhangad": {
    "id": "389",
    "code": "389",
    "name": "Nehru Arts and Science College, Kanhangad",
    "clgRef": "Nehru Arts and Science College, Kanhangad, Kasaragod"
  },
  "nehru arts and science college, kanhangad, kasaragod": {
    "id": "389",
    "code": "389",
    "name": "Nehru Arts and Science College, Kanhangad",
    "clgRef": "Nehru Arts and Science College, Kanhangad, Kasaragod"
  },
  "nehruartsandsciencecollegekanhangadkasaragod": {
    "id": "389",
    "code": "389",
    "name": "Nehru Arts and Science College, Kanhangad",
    "clgRef": "Nehru Arts and Science College, Kanhangad, Kasaragod"
  },
  "taliparamba arts and science college, kanhirangad": {
    "id": "420",
    "code": "420",
    "name": "Taliparamba Arts and Science College, Kanhirangad",
    "clgRef": "Taliparamba Arts & Science College, Kanhirangad P.O., Taliparamba"
  },
  "taliparambaartsandsciencecollegekanhirangad": {
    "id": "420",
    "code": "420",
    "name": "Taliparamba Arts and Science College, Kanhirangad",
    "clgRef": "Taliparamba Arts & Science College, Kanhirangad P.O., Taliparamba"
  },
  "taliparamba arts & science college, kanhirangad p.o., taliparamba": {
    "id": "420",
    "code": "420",
    "name": "Taliparamba Arts and Science College, Kanhirangad",
    "clgRef": "Taliparamba Arts & Science College, Kanhirangad P.O., Taliparamba"
  },
  "taliparambaartssciencecollegekanhirangadpotaliparamba": {
    "id": "420",
    "code": "420",
    "name": "Taliparamba Arts and Science College, Kanhirangad",
    "clgRef": "Taliparamba Arts & Science College, Kanhirangad P.O., Taliparamba"
  },
  "naher arts and science college, kanhirode": {
    "id": "385",
    "code": "385",
    "name": "Naher Arts and Science College, Kanhirode",
    "clgRef": "NAHER Arts & Science College, Kanhirode, Kannur"
  },
  "naherartsandsciencecollegekanhirode": {
    "id": "385",
    "code": "385",
    "name": "Naher Arts and Science College, Kanhirode",
    "clgRef": "NAHER Arts & Science College, Kanhirode, Kannur"
  },
  "naher arts & science college, kanhirode, kannur": {
    "id": "385",
    "code": "385",
    "name": "Naher Arts and Science College, Kanhirode",
    "clgRef": "NAHER Arts & Science College, Kanhirode, Kannur"
  },
  "naherartssciencecollegekanhirodekannur": {
    "id": "385",
    "code": "385",
    "name": "Naher Arts and Science College, Kanhirode",
    "clgRef": "NAHER Arts & Science College, Kanhirode, Kannur"
  },
  "s.e.s college, sreekandapuram": {
    "id": "404",
    "code": "404",
    "name": "S.E.S College, Sreekandapuram",
    "clgRef": "SES College, Sreekandapuram, Kannur"
  },
  "sescollegesreekandapuram": {
    "id": "404",
    "code": "404",
    "name": "S.E.S College, Sreekandapuram",
    "clgRef": "SES College, Sreekandapuram, Kannur"
  },
  "ses college, sreekandapuram, kannur": {
    "id": "404",
    "code": "404",
    "name": "S.E.S College, Sreekandapuram",
    "clgRef": "SES College, Sreekandapuram, Kannur"
  },
  "sescollegesreekandapuramkannur": {
    "id": "404",
    "code": "404",
    "name": "S.E.S College, Sreekandapuram",
    "clgRef": "SES College, Sreekandapuram, Kannur"
  },
  "sree narayana college of management studies, periya": {
    "id": "410",
    "code": "410",
    "name": "Sree Narayana College of Management Studies, Periya",
    "clgRef": "Sree Narayana College of Management Studies Periya,Haripuram"
  },
  "sreenarayanacollegeofmanagementstudiesperiya": {
    "id": "410",
    "code": "410",
    "name": "Sree Narayana College of Management Studies, Periya",
    "clgRef": "Sree Narayana College of Management Studies Periya,Haripuram"
  },
  "sree narayana college of management studies periya,haripuram": {
    "id": "410",
    "code": "410",
    "name": "Sree Narayana College of Management Studies, Periya",
    "clgRef": "Sree Narayana College of Management Studies Periya,Haripuram"
  },
  "sreenarayanacollegeofmanagementstudiesperiyaharipuram": {
    "id": "410",
    "code": "410",
    "name": "Sree Narayana College of Management Studies, Periya",
    "clgRef": "Sree Narayana College of Management Studies Periya,Haripuram"
  },
  "nirmalagiri college, kuthuparamba": {
    "id": "214",
    "code": "214",
    "name": "Nirmalagiri College, Kuthuparamba",
    "clgRef": "Nirmalagiri College, Kuthuparamba, Kannur"
  },
  "nirmalagiricollegekuthuparamba": {
    "id": "214",
    "code": "214",
    "name": "Nirmalagiri College, Kuthuparamba",
    "clgRef": "Nirmalagiri College, Kuthuparamba, Kannur"
  },
  "nirmalagiri college, kuthuparamba, kannur": {
    "id": "214",
    "code": "214",
    "name": "Nirmalagiri College, Kuthuparamba",
    "clgRef": "Nirmalagiri College, Kuthuparamba, Kannur"
  },
  "nirmalagiricollegekuthuparambakannur": {
    "id": "214",
    "code": "214",
    "name": "Nirmalagiri College, Kuthuparamba",
    "clgRef": "Nirmalagiri College, Kuthuparamba, Kannur"
  },
  "beja model college of arts & science": {
    "id": "337",
    "code": "337",
    "name": "BEJA Model College of Arts & Science",
    "clgRef": "BEJA Model College of Arts & Science ,Sankanamoola,Beja,Nettanige P.O,Mulleria,Kasargod"
  },
  "bejamodelcollegeofartsscience": {
    "id": "337",
    "code": "337",
    "name": "BEJA Model College of Arts & Science",
    "clgRef": "BEJA Model College of Arts & Science ,Sankanamoola,Beja,Nettanige P.O,Mulleria,Kasargod"
  },
  "beja model college of arts & science ,sankanamoola,beja,nettanige p.o,mulleria,kasargod": {
    "id": "337",
    "code": "337",
    "name": "BEJA Model College of Arts & Science",
    "clgRef": "BEJA Model College of Arts & Science ,Sankanamoola,Beja,Nettanige P.O,Mulleria,Kasargod"
  },
  "bejamodelcollegeofartssciencesankanamoolabejanettanigepomulleriakasargod": {
    "id": "337",
    "code": "337",
    "name": "BEJA Model College of Arts & Science",
    "clgRef": "BEJA Model College of Arts & Science ,Sankanamoola,Beja,Nettanige P.O,Mulleria,Kasargod"
  },
  "government arts and science college, kinanoor, karinthalam": {
    "id": "355",
    "code": "355",
    "name": "Government Arts and Science College, Kinanoor, Karinthalam",
    "clgRef": "Govt Arts & Science College Kinanoor,Karindalam"
  },
  "governmentartsandsciencecollegekinanoorkarinthalam": {
    "id": "355",
    "code": "355",
    "name": "Government Arts and Science College, Kinanoor, Karinthalam",
    "clgRef": "Govt Arts & Science College Kinanoor,Karindalam"
  },
  "govt arts & science college kinanoor,karindalam": {
    "id": "355",
    "code": "355",
    "name": "Government Arts and Science College, Kinanoor, Karinthalam",
    "clgRef": "Govt Arts & Science College Kinanoor,Karindalam"
  },
  "govtartssciencecollegekinanoorkarindalam": {
    "id": "355",
    "code": "355",
    "name": "Government Arts and Science College, Kinanoor, Karinthalam",
    "clgRef": "Govt Arts & Science College Kinanoor,Karindalam"
  },
  "e.k. nayanar memorial govt. college, elerithattu": {
    "id": "332",
    "code": "332",
    "name": "E.K. Nayanar Memorial Govt. College, Elerithattu",
    "clgRef": "E. K. Nayanar Memorial Govt. College, Elerithattu, Nileshwar"
  },
  "eknayanarmemorialgovtcollegeelerithattu": {
    "id": "332",
    "code": "332",
    "name": "E.K. Nayanar Memorial Govt. College, Elerithattu",
    "clgRef": "E. K. Nayanar Memorial Govt. College, Elerithattu, Nileshwar"
  },
  "e. k. nayanar memorial govt. college, elerithattu, nileshwar": {
    "id": "332",
    "code": "332",
    "name": "E.K. Nayanar Memorial Govt. College, Elerithattu",
    "clgRef": "E. K. Nayanar Memorial Govt. College, Elerithattu, Nileshwar"
  },
  "eknayanarmemorialgovtcollegeelerithattunileshwar": {
    "id": "332",
    "code": "332",
    "name": "E.K. Nayanar Memorial Govt. College, Elerithattu",
    "clgRef": "E. K. Nayanar Memorial Govt. College, Elerithattu, Nileshwar"
  },
  "mahatma gandhi arts and science college, chendayad": {
    "id": "328",
    "code": "328",
    "name": "Mahatma Gandhi Arts and Science College, Chendayad",
    "clgRef": "Mahatma Gandhi Arts & Science College, Chendayad P.O., Panur"
  },
  "mahatmagandhiartsandsciencecollegechendayad": {
    "id": "328",
    "code": "328",
    "name": "Mahatma Gandhi Arts and Science College, Chendayad",
    "clgRef": "Mahatma Gandhi Arts & Science College, Chendayad P.O., Panur"
  },
  "mahatma gandhi arts & science college, chendayad p.o., panur": {
    "id": "328",
    "code": "328",
    "name": "Mahatma Gandhi Arts and Science College, Chendayad",
    "clgRef": "Mahatma Gandhi Arts & Science College, Chendayad P.O., Panur"
  },
  "mahatmagandhiartssciencecollegechendayadpopanur": {
    "id": "328",
    "code": "328",
    "name": "Mahatma Gandhi Arts and Science College, Chendayad",
    "clgRef": "Mahatma Gandhi Arts & Science College, Chendayad P.O., Panur"
  },
  "sibga institute of advanced studies, irikkur": {
    "id": "406",
    "code": "406",
    "name": "SIBGA Institute of Advanced Studies, Irikkur",
    "clgRef": "Sibga Institute of Advanced Studies,Kalliad P.O.,Irikkur, Kannur"
  },
  "sibgainstituteofadvancedstudiesirikkur": {
    "id": "406",
    "code": "406",
    "name": "SIBGA Institute of Advanced Studies, Irikkur",
    "clgRef": "Sibga Institute of Advanced Studies,Kalliad P.O.,Irikkur, Kannur"
  },
  "sibga institute of advanced studies,kalliad p.o.,irikkur, kannur": {
    "id": "406",
    "code": "406",
    "name": "SIBGA Institute of Advanced Studies, Irikkur",
    "clgRef": "Sibga Institute of Advanced Studies,Kalliad P.O.,Irikkur, Kannur"
  },
  "sibgainstituteofadvancedstudieskalliadpoirikkurkannur": {
    "id": "406",
    "code": "406",
    "name": "SIBGA Institute of Advanced Studies, Irikkur",
    "clgRef": "Sibga Institute of Advanced Studies,Kalliad P.O.,Irikkur, Kannur"
  },
  "n.a.m college, kallikandy": {
    "id": "387",
    "code": "387",
    "name": "N.A.M College, Kallikandy",
    "clgRef": "N.A.M. College, Kallikandy, Thuvakunnu P.O., Kannur"
  },
  "namcollegekallikandy": {
    "id": "387",
    "code": "387",
    "name": "N.A.M College, Kallikandy",
    "clgRef": "N.A.M. College, Kallikandy, Thuvakunnu P.O., Kannur"
  },
  "n.a.m. college, kallikandy, thuvakunnu p.o., kannur": {
    "id": "387",
    "code": "387",
    "name": "N.A.M College, Kallikandy",
    "clgRef": "N.A.M. College, Kallikandy, Thuvakunnu P.O., Kannur"
  },
  "namcollegekallikandythuvakunnupokannur": {
    "id": "387",
    "code": "387",
    "name": "N.A.M College, Kallikandy",
    "clgRef": "N.A.M. College, Kallikandy, Thuvakunnu P.O., Kannur"
  },
  "sa-a-diya arts and science college, koliyadukkam": {
    "id": "402",
    "code": "402",
    "name": "Sa-A-Diya Arts and Science College, Koliyadukkam",
    "clgRef": "Sa-A-Diya Arts & Science College, Koliyadukkam, Kalanad"
  },
  "saadiyaartsandsciencecollegekoliyadukkam": {
    "id": "402",
    "code": "402",
    "name": "Sa-A-Diya Arts and Science College, Koliyadukkam",
    "clgRef": "Sa-A-Diya Arts & Science College, Koliyadukkam, Kalanad"
  },
  "sa-a-diya arts & science college, koliyadukkam, kalanad": {
    "id": "402",
    "code": "402",
    "name": "Sa-A-Diya Arts and Science College, Koliyadukkam",
    "clgRef": "Sa-A-Diya Arts & Science College, Koliyadukkam, Kalanad"
  },
  "saadiyaartssciencecollegekoliyadukkamkalanad": {
    "id": "402",
    "code": "402",
    "name": "Sa-A-Diya Arts and Science College, Koliyadukkam",
    "clgRef": "Sa-A-Diya Arts & Science College, Koliyadukkam, Kalanad"
  },
  "c.k nair arts and management college, hosdurg": {
    "id": "341",
    "code": "341",
    "name": "C.K Nair Arts and Management College, Hosdurg",
    "clgRef": "C.K. Nair Arts & Management College, Padnekat, Kanhangad, Kasaragod"
  },
  "cknairartsandmanagementcollegehosdurg": {
    "id": "341",
    "code": "341",
    "name": "C.K Nair Arts and Management College, Hosdurg",
    "clgRef": "C.K. Nair Arts & Management College, Padnekat, Kanhangad, Kasaragod"
  },
  "c.k. nair arts & management college, padnekat, kanhangad, kasaragod": {
    "id": "341",
    "code": "341",
    "name": "C.K Nair Arts and Management College, Hosdurg",
    "clgRef": "C.K. Nair Arts & Management College, Padnekat, Kanhangad, Kasaragod"
  },
  "cknairartsmanagementcollegepadnekatkanhangadkasaragod": {
    "id": "341",
    "code": "341",
    "name": "C.K Nair Arts and Management College, Hosdurg",
    "clgRef": "C.K. Nair Arts & Management College, Padnekat, Kanhangad, Kasaragod"
  },
  "malik dinar college of graduate studies, seethangoli": {
    "id": "375",
    "code": "375",
    "name": "Malik Dinar College of Graduate Studies, Seethangoli",
    "clgRef": "Malik Dinar College of Graduate Studies, Seethangoli"
  },
  "malikdinarcollegeofgraduatestudiesseethangoli": {
    "id": "375",
    "code": "375",
    "name": "Malik Dinar College of Graduate Studies, Seethangoli",
    "clgRef": "Malik Dinar College of Graduate Studies, Seethangoli"
  },
  "concord arts and science college, muttannur": {
    "id": "346",
    "code": "346",
    "name": "Concord Arts and Science College, Muttannur",
    "clgRef": "Concord Arts & Science College, Muttannur, Kannur"
  },
  "concordartsandsciencecollegemuttannur": {
    "id": "346",
    "code": "346",
    "name": "Concord Arts and Science College, Muttannur",
    "clgRef": "Concord Arts & Science College, Muttannur, Kannur"
  },
  "concord arts & science college, muttannur, kannur": {
    "id": "346",
    "code": "346",
    "name": "Concord Arts and Science College, Muttannur",
    "clgRef": "Concord Arts & Science College, Muttannur, Kannur"
  },
  "concordartssciencecollegemuttannurkannur": {
    "id": "346",
    "code": "346",
    "name": "Concord Arts and Science College, Muttannur",
    "clgRef": "Concord Arts & Science College, Muttannur, Kannur"
  },
  "don bosco arts and science college, angadikadavu": {
    "id": "351",
    "code": "351",
    "name": "Don Bosco Arts and Science College, Angadikadavu",
    "clgRef": "Don Bosco Arts & Science College, Angadikkadavu, Kannur P.O."
  },
  "donboscoartsandsciencecollegeangadikadavu": {
    "id": "351",
    "code": "351",
    "name": "Don Bosco Arts and Science College, Angadikadavu",
    "clgRef": "Don Bosco Arts & Science College, Angadikkadavu, Kannur P.O."
  },
  "don bosco arts & science college, angadikkadavu, kannur p.o.": {
    "id": "351",
    "code": "351",
    "name": "Don Bosco Arts and Science College, Angadikadavu",
    "clgRef": "Don Bosco Arts & Science College, Angadikkadavu, Kannur P.O."
  },
  "donboscoartssciencecollegeangadikkadavukannurpo": {
    "id": "351",
    "code": "351",
    "name": "Don Bosco Arts and Science College, Angadikadavu",
    "clgRef": "Don Bosco Arts & Science College, Angadikkadavu, Kannur P.O."
  },
  "st. pius x college, rajapuram, kasaragod": {
    "id": "418",
    "code": "418",
    "name": "St. Pius X College, Rajapuram",
    "clgRef": "St. Pius X College, Rajapuram, Kasaragod"
  },
  "stpiusxcollegerajapuramkasaragod": {
    "id": "418",
    "code": "418",
    "name": "St. Pius X College, Rajapuram",
    "clgRef": "St. Pius X College, Rajapuram, Kasaragod"
  },
  "morazha co-op arts and science college, morazha": {
    "id": "382",
    "code": "382",
    "name": "Morazha Co-op Arts and Science College, Morazha",
    "clgRef": "Morazha Co-operative Arts & Science College, Morazha P.O., Kannur"
  },
  "morazhacoopartsandsciencecollegemorazha": {
    "id": "382",
    "code": "382",
    "name": "Morazha Co-op Arts and Science College, Morazha",
    "clgRef": "Morazha Co-operative Arts & Science College, Morazha P.O., Kannur"
  },
  "morazha co-operative arts & science college, morazha p.o., kannur": {
    "id": "382",
    "code": "382",
    "name": "Morazha Co-op Arts and Science College, Morazha",
    "clgRef": "Morazha Co-operative Arts & Science College, Morazha P.O., Kannur"
  },
  "morazhacooperativeartssciencecollegemorazhapokannur": {
    "id": "382",
    "code": "382",
    "name": "Morazha Co-op Arts and Science College, Morazha",
    "clgRef": "Morazha Co-operative Arts & Science College, Morazha P.O., Kannur"
  },
  "wadihuda institute of research and advanced studies, vilayancode": {
    "id": "424",
    "code": "424",
    "name": "Wadihuda Institute of Research and Advanced Studies, Vilayancode",
    "clgRef": "Wadihuda Institute of Research and Advanced Studies, Vilayancode"
  },
  "wadihudainstituteofresearchandadvancedstudiesvilayancode": {
    "id": "424",
    "code": "424",
    "name": "Wadihuda Institute of Research and Advanced Studies, Vilayancode",
    "clgRef": "Wadihuda Institute of Research and Advanced Studies, Vilayancode"
  },
  "govt. college, peringome": {
    "id": "360",
    "code": "360",
    "name": "Govt. College, Peringome",
    "clgRef": "Govt. College Peringome, Peringome P.O., Payyannur, Kannur"
  },
  "govtcollegeperingome": {
    "id": "360",
    "code": "360",
    "name": "Govt. College, Peringome",
    "clgRef": "Govt. College Peringome, Peringome P.O., Payyannur, Kannur"
  },
  "govt. college peringome, peringome p.o., payyannur, kannur": {
    "id": "360",
    "code": "360",
    "name": "Govt. College, Peringome",
    "clgRef": "Govt. College Peringome, Peringome P.O., Payyannur, Kannur"
  },
  "govtcollegeperingomeperingomepopayyannurkannur": {
    "id": "360",
    "code": "360",
    "name": "Govt. College, Peringome",
    "clgRef": "Govt. College Peringome, Peringome P.O., Payyannur, Kannur"
  },
  "st. mary's arts & science college, cherupanathady": {
    "id": "416",
    "code": "416",
    "name": "St. Mary's Arts & Science College, Cherupanathady",
    "clgRef": "St.Mary's Arts & Science College,cherupanathady,Panathady P.O,Rajapuram Via,Kasargod"
  },
  "stmarysartssciencecollegecherupanathady": {
    "id": "416",
    "code": "416",
    "name": "St. Mary's Arts & Science College, Cherupanathady",
    "clgRef": "St.Mary's Arts & Science College,cherupanathady,Panathady P.O,Rajapuram Via,Kasargod"
  },
  "st.mary's arts & science college,cherupanathady,panathady p.o,rajapuram via,kasargod": {
    "id": "416",
    "code": "416",
    "name": "St. Mary's Arts & Science College, Cherupanathady",
    "clgRef": "St.Mary's Arts & Science College,cherupanathady,Panathady P.O,Rajapuram Via,Kasargod"
  },
  "stmarysartssciencecollegecherupanathadypanathadyporajapuramviakasargod": {
    "id": "416",
    "code": "416",
    "name": "St. Mary's Arts & Science College, Cherupanathady",
    "clgRef": "St.Mary's Arts & Science College,cherupanathady,Panathady P.O,Rajapuram Via,Kasargod"
  },
  "hermann gundert college of advanced studies, thalassery": {
    "id": "120",
    "code": "120",
    "name": "Hermann Gundert college of Advanced Studies, Thalassery",
    "clgRef": "Hermann Gundert College of Advanced Studies, Thalassery"
  },
  "hermanngundertcollegeofadvancedstudiesthalassery": {
    "id": "120",
    "code": "120",
    "name": "Hermann Gundert college of Advanced Studies, Thalassery",
    "clgRef": "Hermann Gundert College of Advanced Studies, Thalassery"
  },
  "sree narayana guru college of advanced studies, thottada": {
    "id": "412",
    "code": "412",
    "name": "Sree Narayana Guru College of Advanced Studies, Thottada",
    "clgRef": "Sree Narayana Guru College of Advanced Studies, Thottada, Kannur"
  },
  "sreenarayanagurucollegeofadvancedstudiesthottada": {
    "id": "412",
    "code": "412",
    "name": "Sree Narayana Guru College of Advanced Studies, Thottada",
    "clgRef": "Sree Narayana Guru College of Advanced Studies, Thottada, Kannur"
  },
  "sree narayana guru college of advanced studies, thottada, kannur": {
    "id": "412",
    "code": "412",
    "name": "Sree Narayana Guru College of Advanced Studies, Thottada",
    "clgRef": "Sree Narayana Guru College of Advanced Studies, Thottada, Kannur"
  },
  "sreenarayanagurucollegeofadvancedstudiesthottadakannur": {
    "id": "412",
    "code": "412",
    "name": "Sree Narayana Guru College of Advanced Studies, Thottada",
    "clgRef": "Sree Narayana Guru College of Advanced Studies, Thottada, Kannur"
  },
  "tellicherry institute of advanced studies": {
    "id": "421",
    "code": "421",
    "name": "Tellicherry Institute of Advanced Studies",
    "clgRef": "Tellicherry Institute of Advanced Studies,Kundoormala, West Ponniam PO,Thalassery"
  },
  "tellicherryinstituteofadvancedstudies": {
    "id": "421",
    "code": "421",
    "name": "Tellicherry Institute of Advanced Studies",
    "clgRef": "Tellicherry Institute of Advanced Studies,Kundoormala, West Ponniam PO,Thalassery"
  },
  "tellicherry institute of advanced studies,kundoormala, west ponniam po,thalassery": {
    "id": "421",
    "code": "421",
    "name": "Tellicherry Institute of Advanced Studies",
    "clgRef": "Tellicherry Institute of Advanced Studies,Kundoormala, West Ponniam PO,Thalassery"
  },
  "tellicherryinstituteofadvancedstudieskundoormalawestponniampothalassery": {
    "id": "421",
    "code": "421",
    "name": "Tellicherry Institute of Advanced Studies",
    "clgRef": "Tellicherry Institute of Advanced Studies,Kundoormala, West Ponniam PO,Thalassery"
  },
  "govt. arts and science college, uduma": {
    "id": "357",
    "code": "357",
    "name": "Govt. Arts and Science College, Uduma",
    "clgRef": "Govt. Arts & Science College, Uduma, Pallaram, Kasaragod"
  },
  "govtartsandsciencecollegeuduma": {
    "id": "357",
    "code": "357",
    "name": "Govt. Arts and Science College, Uduma",
    "clgRef": "Govt. Arts & Science College, Uduma, Pallaram, Kasaragod"
  },
  "govt. arts & science college, uduma, pallaram, kasaragod": {
    "id": "357",
    "code": "357",
    "name": "Govt. Arts and Science College, Uduma",
    "clgRef": "Govt. Arts & Science College, Uduma, Pallaram, Kasaragod"
  },
  "govtartssciencecollegeudumapallaramkasaragod": {
    "id": "357",
    "code": "357",
    "name": "Govt. Arts and Science College, Uduma",
    "clgRef": "Govt. Arts & Science College, Uduma, Pallaram, Kasaragod"
  },
  "govt. model degree college-rusa, thrissilery": {
    "id": "121",
    "code": "121",
    "name": "Govt. Model Degree College-RUSA, Thrissilery",
    "clgRef": "Govt. Model  Degree College-RUSA Thrissilery ,Mananthavady,Wayanad"
  },
  "govtmodeldegreecollegerusathrissilery": {
    "id": "121",
    "code": "121",
    "name": "Govt. Model Degree College-RUSA, Thrissilery",
    "clgRef": "Govt. Model  Degree College-RUSA Thrissilery ,Mananthavady,Wayanad"
  },
  "govt. model  degree college-rusa thrissilery ,mananthavady,wayanad": {
    "id": "121",
    "code": "121",
    "name": "Govt. Model Degree College-RUSA, Thrissilery",
    "clgRef": "Govt. Model  Degree College-RUSA Thrissilery ,Mananthavady,Wayanad"
  },
  "govtmodeldegreecollegerusathrissilerymananthavadywayanad": {
    "id": "121",
    "code": "121",
    "name": "Govt. Model Degree College-RUSA, Thrissilery",
    "clgRef": "Govt. Model  Degree College-RUSA Thrissilery ,Mananthavady,Wayanad"
  },
  "co-operative arts and science college, madai": {
    "id": "347",
    "code": "347",
    "name": "Co-operative Arts and Science College, Madai",
    "clgRef": "Co-Operative Arts & Science College, Madai P.O., Pazhayangadi R.S."
  },
  "cooperativeartsandsciencecollegemadai": {
    "id": "347",
    "code": "347",
    "name": "Co-operative Arts and Science College, Madai",
    "clgRef": "Co-Operative Arts & Science College, Madai P.O., Pazhayangadi R.S."
  },
  "co-operative arts & science college, madai p.o., pazhayangadi r.s.": {
    "id": "347",
    "code": "347",
    "name": "Co-operative Arts and Science College, Madai",
    "clgRef": "Co-Operative Arts & Science College, Madai P.O., Pazhayangadi R.S."
  },
  "cooperativeartssciencecollegemadaipopazhayangadirs": {
    "id": "347",
    "code": "347",
    "name": "Co-operative Arts and Science College, Madai",
    "clgRef": "Co-Operative Arts & Science College, Madai P.O., Pazhayangadi R.S."
  },
  "college of applied science, manjeswaram, kumbla": {
    "id": "344",
    "code": "344",
    "name": "College of Applied Science, Manjeswaram, Kumbla",
    "clgRef": "College of Applied Science, Manjeswaram, Kumbala"
  },
  "collegeofappliedsciencemanjeswaramkumbla": {
    "id": "344",
    "code": "344",
    "name": "College of Applied Science, Manjeswaram, Kumbla",
    "clgRef": "College of Applied Science, Manjeswaram, Kumbala"
  },
  "college of applied science, manjeswaram, kumbala": {
    "id": "344",
    "code": "344",
    "name": "College of Applied Science, Manjeswaram, Kumbla",
    "clgRef": "College of Applied Science, Manjeswaram, Kumbala"
  },
  "collegeofappliedsciencemanjeswaramkumbala": {
    "id": "344",
    "code": "344",
    "name": "College of Applied Science, Manjeswaram, Kumbla",
    "clgRef": "College of Applied Science, Manjeswaram, Kumbala"
  },
  "college of applied science (ihrd), payyannur (neruvambram)": {
    "id": "329",
    "code": "329",
    "name": "College of Applied Science (IHRD), Payyannur (Neruvambram)",
    "clgRef": "College of Applied Science, Neruvambaram, payyanur, Pazhayangadi P.O."
  },
  "collegeofappliedscienceihrdpayyannurneruvambram": {
    "id": "329",
    "code": "329",
    "name": "College of Applied Science (IHRD), Payyannur (Neruvambram)",
    "clgRef": "College of Applied Science, Neruvambaram, payyanur, Pazhayangadi P.O."
  },
  "college of applied science, neruvambaram, payyanur, pazhayangadi p.o.": {
    "id": "329",
    "code": "329",
    "name": "College of Applied Science (IHRD), Payyannur (Neruvambram)",
    "clgRef": "College of Applied Science, Neruvambaram, payyanur, Pazhayangadi P.O."
  },
  "collegeofappliedscienceneruvambarampayyanurpazhayangadipo": {
    "id": "329",
    "code": "329",
    "name": "College of Applied Science (IHRD), Payyannur (Neruvambram)",
    "clgRef": "College of Applied Science, Neruvambaram, payyanur, Pazhayangadi P.O."
  },
  "nirmalagiri college of advanced studies, kuthuparamba": {
    "id": "392",
    "code": "392",
    "name": "Nirmalagiri College of Advanced Studies, Kuthuparamba",
    "clgRef": "Nirmalagiri College of Advanced Studies, Nirmalagiri , Kuthuparamba"
  },
  "nirmalagiricollegeofadvancedstudieskuthuparamba": {
    "id": "392",
    "code": "392",
    "name": "Nirmalagiri College of Advanced Studies, Kuthuparamba",
    "clgRef": "Nirmalagiri College of Advanced Studies, Nirmalagiri , Kuthuparamba"
  },
  "nirmalagiri college of advanced studies, nirmalagiri , kuthuparamba": {
    "id": "392",
    "code": "392",
    "name": "Nirmalagiri College of Advanced Studies, Kuthuparamba",
    "clgRef": "Nirmalagiri College of Advanced Studies, Nirmalagiri , Kuthuparamba"
  },
  "nirmalagiricollegeofadvancedstudiesnirmalagirikuthuparamba": {
    "id": "392",
    "code": "392",
    "name": "Nirmalagiri College of Advanced Studies, Kuthuparamba",
    "clgRef": "Nirmalagiri College of Advanced Studies, Nirmalagiri , Kuthuparamba"
  },
  "e m s memorial college of applied science, iritty": {
    "id": "354",
    "code": "354",
    "name": "E M S Memorial College of Applied Science, Iritty",
    "clgRef": "EMS Memorial College of Applied Science, Vallithode, Iritty, Kannur"
  },
  "emsmemorialcollegeofappliedscienceiritty": {
    "id": "354",
    "code": "354",
    "name": "E M S Memorial College of Applied Science, Iritty",
    "clgRef": "EMS Memorial College of Applied Science, Vallithode, Iritty, Kannur"
  },
  "ems memorial college of applied science, vallithode, iritty, kannur": {
    "id": "354",
    "code": "354",
    "name": "E M S Memorial College of Applied Science, Iritty",
    "clgRef": "EMS Memorial College of Applied Science, Vallithode, Iritty, Kannur"
  },
  "emsmemorialcollegeofappliedsciencevallithodeirittykannur": {
    "id": "354",
    "code": "354",
    "name": "E M S Memorial College of Applied Science, Iritty",
    "clgRef": "EMS Memorial College of Applied Science, Vallithode, Iritty, Kannur"
  },
  "deva matha arts and science college, paisakari": {
    "id": "350",
    "code": "350",
    "name": "Deva Matha Arts and Science College, Paisakari",
    "clgRef": "Deva Matha Arts & Science College, Paisakari P.O., Kannur"
  },
  "devamathaartsandsciencecollegepaisakari": {
    "id": "350",
    "code": "350",
    "name": "Deva Matha Arts and Science College, Paisakari",
    "clgRef": "Deva Matha Arts & Science College, Paisakari P.O., Kannur"
  },
  "deva matha arts & science college, paisakari p.o., kannur": {
    "id": "350",
    "code": "350",
    "name": "Deva Matha Arts and Science College, Paisakari",
    "clgRef": "Deva Matha Arts & Science College, Paisakari P.O., Kannur"
  },
  "devamathaartssciencecollegepaisakaripokannur": {
    "id": "350",
    "code": "350",
    "name": "Deva Matha Arts and Science College, Paisakari",
    "clgRef": "Deva Matha Arts & Science College, Paisakari P.O., Kannur"
  },
  "khansa women's college for advanced studies, kumbla, kasargod": {
    "id": "367",
    "code": "367",
    "name": "Khansa Women's College for Advanced Studies, Kumbla, Kasargod",
    "clgRef": "Khansa Women's College for Advanced Studies, Milekallu, Kumbla"
  },
  "khansawomenscollegeforadvancedstudieskumblakasargod": {
    "id": "367",
    "code": "367",
    "name": "Khansa Women's College for Advanced Studies, Kumbla, Kasargod",
    "clgRef": "Khansa Women's College for Advanced Studies, Milekallu, Kumbla"
  },
  "khansa women's college for advanced studies, milekallu, kumbla": {
    "id": "367",
    "code": "367",
    "name": "Khansa Women's College for Advanced Studies, Kumbla, Kasargod",
    "clgRef": "Khansa Women's College for Advanced Studies, Milekallu, Kumbla"
  },
  "khansawomenscollegeforadvancedstudiesmilekallukumbla": {
    "id": "367",
    "code": "367",
    "name": "Khansa Women's College for Advanced Studies, Kumbla, Kasargod",
    "clgRef": "Khansa Women's College for Advanced Studies, Milekallu, Kumbla"
  },
  "mary matha arts and science college, mananthavady": {
    "id": "378",
    "code": "378",
    "name": "Mary Matha Arts and Science College, Mananthavady",
    "clgRef": "Mary Matha Arts & Science College, Vemom P.O., Mananthavady, Waynad"
  },
  "marymathaartsandsciencecollegemananthavady": {
    "id": "378",
    "code": "378",
    "name": "Mary Matha Arts and Science College, Mananthavady",
    "clgRef": "Mary Matha Arts & Science College, Vemom P.O., Mananthavady, Waynad"
  },
  "mary matha arts & science college, vemom p.o., mananthavady, waynad": {
    "id": "378",
    "code": "378",
    "name": "Mary Matha Arts and Science College, Mananthavady",
    "clgRef": "Mary Matha Arts & Science College, Vemom P.O., Mananthavady, Waynad"
  },
  "marymathaartssciencecollegevemompomananthavadywaynad": {
    "id": "378",
    "code": "378",
    "name": "Mary Matha Arts and Science College, Mananthavady",
    "clgRef": "Mary Matha Arts & Science College, Vemom P.O., Mananthavady, Waynad"
  },
  "peoples co-operative arts and science college, munnad": {
    "id": "397",
    "code": "397",
    "name": "Peoples Co-operative Arts and Science College, Munnad",
    "clgRef": "People's Co-operative Arts & Science College, Munnad, Chengala"
  },
  "peoplescooperativeartsandsciencecollegemunnad": {
    "id": "397",
    "code": "397",
    "name": "Peoples Co-operative Arts and Science College, Munnad",
    "clgRef": "People's Co-operative Arts & Science College, Munnad, Chengala"
  },
  "people's co-operative arts & science college, munnad, chengala": {
    "id": "397",
    "code": "397",
    "name": "Peoples Co-operative Arts and Science College, Munnad",
    "clgRef": "People's Co-operative Arts & Science College, Munnad, Chengala"
  },
  "peoplescooperativeartssciencecollegemunnadchengala": {
    "id": "397",
    "code": "397",
    "name": "Peoples Co-operative Arts and Science College, Munnad",
    "clgRef": "People's Co-operative Arts & Science College, Munnad, Chengala"
  },
  "dr.apj abdul kalam college of professional studies ,ulikkal": {
    "id": "353",
    "code": "353",
    "name": "Dr.APJ Abdul Kalam College of Professional Studies ,Ulikkal",
    "clgRef": "Dr. APJ AbdulKalam College of Professional Studies,Ulikkal,Kannur"
  },
  "drapjabdulkalamcollegeofprofessionalstudiesulikkal": {
    "id": "353",
    "code": "353",
    "name": "Dr.APJ Abdul Kalam College of Professional Studies ,Ulikkal",
    "clgRef": "Dr. APJ AbdulKalam College of Professional Studies,Ulikkal,Kannur"
  },
  "dr. apj abdulkalam college of professional studies,ulikkal,kannur": {
    "id": "353",
    "code": "353",
    "name": "Dr.APJ Abdul Kalam College of Professional Studies ,Ulikkal",
    "clgRef": "Dr. APJ AbdulKalam College of Professional Studies,Ulikkal,Kannur"
  },
  "drapjabdulkalamcollegeofprofessionalstudiesulikkalkannur": {
    "id": "353",
    "code": "353",
    "name": "Dr.APJ Abdul Kalam College of Professional Studies ,Ulikkal",
    "clgRef": "Dr. APJ AbdulKalam College of Professional Studies,Ulikkal,Kannur"
  },
  "mm knowledge arts and science college, thaliparamba": {
    "id": "380",
    "code": "380",
    "name": "MM Knowledge Arts and Science College, Thaliparamba",
    "clgRef": "MM Knowledge Arts & Science College, Thaliparamba, Kannur"
  },
  "mmknowledgeartsandsciencecollegethaliparamba": {
    "id": "380",
    "code": "380",
    "name": "MM Knowledge Arts and Science College, Thaliparamba",
    "clgRef": "MM Knowledge Arts & Science College, Thaliparamba, Kannur"
  },
  "mm knowledge arts & science college, thaliparamba, kannur": {
    "id": "380",
    "code": "380",
    "name": "MM Knowledge Arts and Science College, Thaliparamba",
    "clgRef": "MM Knowledge Arts & Science College, Thaliparamba, Kannur"
  },
  "mmknowledgeartssciencecollegethaliparambakannur": {
    "id": "380",
    "code": "380",
    "name": "MM Knowledge Arts and Science College, Thaliparamba",
    "clgRef": "MM Knowledge Arts & Science College, Thaliparamba, Kannur"
  },
  "mahatma gandhi college, iritty": {
    "id": "372",
    "code": "372",
    "name": "Mahatma Gandhi College, Iritty",
    "clgRef": "Mahatma Gandhi College, Iritty, Keezhur P.O., Kannur"
  },
  "mahatmagandhicollegeiritty": {
    "id": "372",
    "code": "372",
    "name": "Mahatma Gandhi College, Iritty",
    "clgRef": "Mahatma Gandhi College, Iritty, Keezhur P.O., Kannur"
  },
  "mahatma gandhi college, iritty, keezhur p.o., kannur": {
    "id": "372",
    "code": "372",
    "name": "Mahatma Gandhi College, Iritty",
    "clgRef": "Mahatma Gandhi College, Iritty, Keezhur P.O., Kannur"
  },
  "mahatmagandhicollegeirittykeezhurpokannur": {
    "id": "372",
    "code": "372",
    "name": "Mahatma Gandhi College, Iritty",
    "clgRef": "Mahatma Gandhi College, Iritty, Keezhur P.O., Kannur"
  },
  "st. mary's college, bela": {
    "id": "417",
    "code": "417",
    "name": "St. Mary's College, Bela",
    "clgRef": "St. Mary's College, Bela, Kasargod"
  },
  "stmaryscollegebela": {
    "id": "417",
    "code": "417",
    "name": "St. Mary's College, Bela",
    "clgRef": "St. Mary's College, Bela, Kasargod"
  },
  "st. mary's college, bela, kasargod": {
    "id": "417",
    "code": "417",
    "name": "St. Mary's College, Bela",
    "clgRef": "St. Mary's College, Bela, Kasargod"
  },
  "stmaryscollegebelakasargod": {
    "id": "417",
    "code": "417",
    "name": "St. Mary's College, Bela",
    "clgRef": "St. Mary's College, Bela, Kasargod"
  },
  "amsteck arts and science college, kalliassery": {
    "id": "334",
    "code": "334",
    "name": "AMSTECK Arts and Science College, Kalliassery",
    "clgRef": "AMSTECK Arts & Science College, Kalliassery, Ancham Peedika P.O."
  },
  "amsteckartsandsciencecollegekalliassery": {
    "id": "334",
    "code": "334",
    "name": "AMSTECK Arts and Science College, Kalliassery",
    "clgRef": "AMSTECK Arts & Science College, Kalliassery, Ancham Peedika P.O."
  },
  "amsteck arts & science college, kalliassery, ancham peedika p.o.": {
    "id": "334",
    "code": "334",
    "name": "AMSTECK Arts and Science College, Kalliassery",
    "clgRef": "AMSTECK Arts & Science College, Kalliassery, Ancham Peedika P.O."
  },
  "amsteckartssciencecollegekalliasseryanchampeedikapo": {
    "id": "334",
    "code": "334",
    "name": "AMSTECK Arts and Science College, Kalliassery",
    "clgRef": "AMSTECK Arts & Science College, Kalliassery, Ancham Peedika P.O."
  },
  "m.e.s. college, naravoor": {
    "id": "379",
    "code": "379",
    "name": "M.E.S. College, Naravoor",
    "clgRef": "M.E.S.College, Naravoor South, Kuthuparamba P.O., Kannur"
  },
  "mescollegenaravoor": {
    "id": "379",
    "code": "379",
    "name": "M.E.S. College, Naravoor",
    "clgRef": "M.E.S.College, Naravoor South, Kuthuparamba P.O., Kannur"
  },
  "m.e.s.college, naravoor south, kuthuparamba p.o., kannur": {
    "id": "379",
    "code": "379",
    "name": "M.E.S. College, Naravoor",
    "clgRef": "M.E.S.College, Naravoor South, Kuthuparamba P.O., Kannur"
  },
  "mescollegenaravoorsouthkuthuparambapokannur": {
    "id": "379",
    "code": "379",
    "name": "M.E.S. College, Naravoor",
    "clgRef": "M.E.S.College, Naravoor South, Kuthuparamba P.O., Kannur"
  },
  "navajyothi college, cherupuzha": {
    "id": "388",
    "code": "388",
    "name": "Navajyothi College, Cherupuzha",
    "clgRef": "Navajyothi College, Cherupuzha, Chunda P.O., Kannur"
  },
  "navajyothicollegecherupuzha": {
    "id": "388",
    "code": "388",
    "name": "Navajyothi College, Cherupuzha",
    "clgRef": "Navajyothi College, Cherupuzha, Chunda P.O., Kannur"
  },
  "navajyothi college, cherupuzha, chunda p.o., kannur": {
    "id": "388",
    "code": "388",
    "name": "Navajyothi College, Cherupuzha",
    "clgRef": "Navajyothi College, Cherupuzha, Chunda P.O., Kannur"
  },
  "navajyothicollegecherupuzhachundapokannur": {
    "id": "388",
    "code": "388",
    "name": "Navajyothi College, Cherupuzha",
    "clgRef": "Navajyothi College, Cherupuzha, Chunda P.O., Kannur"
  },
  "pilathara co-op arts and science college": {
    "id": "398",
    "code": "398",
    "name": "Pilathara Co-op Arts and Science College",
    "clgRef": "Pilathara Co-op Arts & Science College, Pazhichiyil, Nareekamvalli P.O."
  },
  "pilatharacoopartsandsciencecollege": {
    "id": "398",
    "code": "398",
    "name": "Pilathara Co-op Arts and Science College",
    "clgRef": "Pilathara Co-op Arts & Science College, Pazhichiyil, Nareekamvalli P.O."
  },
  "pilathara co-op arts & science college, pazhichiyil, nareekamvalli p.o.": {
    "id": "398",
    "code": "398",
    "name": "Pilathara Co-op Arts and Science College",
    "clgRef": "Pilathara Co-op Arts & Science College, Pazhichiyil, Nareekamvalli P.O."
  },
  "pilatharacoopartssciencecollegepazhichiyilnareekamvallipo": {
    "id": "398",
    "code": "398",
    "name": "Pilathara Co-op Arts and Science College",
    "clgRef": "Pilathara Co-op Arts & Science College, Pazhichiyil, Nareekamvalli P.O."
  },
  "wmo imam gazzali arts and science college, wayanad": {
    "id": "426",
    "code": "426",
    "name": "WMO Imam Gazzali Arts and Science College, Wayanad",
    "clgRef": "WMO Imam Gazzali Arts & Science College, Koolivayal, Panamaram"
  },
  "wmoimamgazzaliartsandsciencecollegewayanad": {
    "id": "426",
    "code": "426",
    "name": "WMO Imam Gazzali Arts and Science College, Wayanad",
    "clgRef": "WMO Imam Gazzali Arts & Science College, Koolivayal, Panamaram"
  },
  "wmo imam gazzali arts & science college, koolivayal, panamaram": {
    "id": "426",
    "code": "426",
    "name": "WMO Imam Gazzali Arts and Science College, Wayanad",
    "clgRef": "WMO Imam Gazzali Arts & Science College, Koolivayal, Panamaram"
  },
  "wmoimamgazzaliartssciencecollegekoolivayalpanamaram": {
    "id": "426",
    "code": "426",
    "name": "WMO Imam Gazzali Arts and Science College, Wayanad",
    "clgRef": "WMO Imam Gazzali Arts & Science College, Koolivayal, Panamaram"
  },
  "chinmaya institute of technology": {
    "id": "119",
    "code": "119",
    "name": "Chinmaya Institute of Technology",
    "clgRef": "Chinmaya Institute of Technology Chala"
  },
  "chinmayainstituteoftechnology": {
    "id": "119",
    "code": "119",
    "name": "Chinmaya Institute of Technology",
    "clgRef": "Chinmaya Institute of Technology Chala"
  },
  "chinmaya institute of technology chala": {
    "id": "119",
    "code": "119",
    "name": "Chinmaya Institute of Technology",
    "clgRef": "Chinmaya Institute of Technology Chala"
  },
  "chinmayainstituteoftechnologychala": {
    "id": "119",
    "code": "119",
    "name": "Chinmaya Institute of Technology",
    "clgRef": "Chinmaya Institute of Technology Chala"
  },
  "chinmaya arts and science college for women, chala": {
    "id": "340",
    "code": "340",
    "name": "Chinmaya Arts and Science College for Women, Chala",
    "clgRef": "Chinmaya Arts & Science College for Women, Govindagiri, Chala"
  },
  "chinmayaartsandsciencecollegeforwomenchala": {
    "id": "340",
    "code": "340",
    "name": "Chinmaya Arts and Science College for Women, Chala",
    "clgRef": "Chinmaya Arts & Science College for Women, Govindagiri, Chala"
  },
  "chinmaya arts & science college for women, govindagiri, chala": {
    "id": "340",
    "code": "340",
    "name": "Chinmaya Arts and Science College for Women, Chala",
    "clgRef": "Chinmaya Arts & Science College for Women, Govindagiri, Chala"
  },
  "chinmayaartssciencecollegeforwomengovindagirichala": {
    "id": "340",
    "code": "340",
    "name": "Chinmaya Arts and Science College for Women, Chala",
    "clgRef": "Chinmaya Arts & Science College for Women, Govindagiri, Chala"
  },
  "sanatana arts and science college, kanhangad": {
    "id": "403",
    "code": "403",
    "name": "Sanatana Arts and Science College, Kanhangad",
    "clgRef": "Sanatana Arts & Science College, Kottappara, Kanhangad,Kasaragod"
  },
  "sanatanaartsandsciencecollegekanhangad": {
    "id": "403",
    "code": "403",
    "name": "Sanatana Arts and Science College, Kanhangad",
    "clgRef": "Sanatana Arts & Science College, Kottappara, Kanhangad,Kasaragod"
  },
  "sanatana arts & science college, kottappara, kanhangad,kasaragod": {
    "id": "403",
    "code": "403",
    "name": "Sanatana Arts and Science College, Kanhangad",
    "clgRef": "Sanatana Arts & Science College, Kottappara, Kanhangad,Kasaragod"
  },
  "sanatanaartssciencecollegekottapparakanhangadkasaragod": {
    "id": "403",
    "code": "403",
    "name": "Sanatana Arts and Science College, Kanhangad",
    "clgRef": "Sanatana Arts & Science College, Kottappara, Kanhangad,Kasaragod"
  },
  "gurudev arts and science college, mathil": {
    "id": "363",
    "code": "363",
    "name": "Gurudev Arts and Science College, Mathil",
    "clgRef": "Gurudev Arts & Science College, Mathil, Mathil P.O., Payyanur, Kannur"
  },
  "gurudevartsandsciencecollegemathil": {
    "id": "363",
    "code": "363",
    "name": "Gurudev Arts and Science College, Mathil",
    "clgRef": "Gurudev Arts & Science College, Mathil, Mathil P.O., Payyanur, Kannur"
  },
  "gurudev arts & science college, mathil, mathil p.o., payyanur, kannur": {
    "id": "363",
    "code": "363",
    "name": "Gurudev Arts and Science College, Mathil",
    "clgRef": "Gurudev Arts & Science College, Mathil, Mathil P.O., Payyanur, Kannur"
  },
  "gurudevartssciencecollegemathilmathilpopayyanurkannur": {
    "id": "363",
    "code": "363",
    "name": "Gurudev Arts and Science College, Mathil",
    "clgRef": "Gurudev Arts & Science College, Mathil, Mathil P.O., Payyanur, Kannur"
  },
  "sunrise college of advanced studies, kuttur, mathamangalam": {
    "id": "419",
    "code": "419",
    "name": "Sunrise College of Advanced Studies, Kuttur, Mathamangalam",
    "clgRef": "SUNRISE COLLEGE OF ADVANCED STUDIES, KUTTUR, P.O. KUTTOOR,MATHAMANGALAM(VIA), KANNUR,PIN 670306"
  },
  "sunrisecollegeofadvancedstudieskutturmathamangalam": {
    "id": "419",
    "code": "419",
    "name": "Sunrise College of Advanced Studies, Kuttur, Mathamangalam",
    "clgRef": "SUNRISE COLLEGE OF ADVANCED STUDIES, KUTTUR, P.O. KUTTOOR,MATHAMANGALAM(VIA), KANNUR,PIN 670306"
  },
  "sunrise college of advanced studies, kuttur, p.o. kuttoor,mathamangalam(via), kannur,pin 670306": {
    "id": "419",
    "code": "419",
    "name": "Sunrise College of Advanced Studies, Kuttur, Mathamangalam",
    "clgRef": "SUNRISE COLLEGE OF ADVANCED STUDIES, KUTTUR, P.O. KUTTOOR,MATHAMANGALAM(VIA), KANNUR,PIN 670306"
  },
  "sunrisecollegeofadvancedstudieskutturpokuttoormathamangalamviakannurpin670306": {
    "id": "419",
    "code": "419",
    "name": "Sunrise College of Advanced Studies, Kuttur, Mathamangalam",
    "clgRef": "SUNRISE COLLEGE OF ADVANCED STUDIES, KUTTUR, P.O. KUTTOOR,MATHAMANGALAM(VIA), KANNUR,PIN 670306"
  },
  "dr. ambedkar arts and science college, periya": {
    "id": "352",
    "code": "352",
    "name": "Dr. Ambedkar Arts and Science College, Periya",
    "clgRef": "Dr. Ambedkar Arts & Science College, Sreesailam, Periya"
  },
  "drambedkarartsandsciencecollegeperiya": {
    "id": "352",
    "code": "352",
    "name": "Dr. Ambedkar Arts and Science College, Periya",
    "clgRef": "Dr. Ambedkar Arts & Science College, Sreesailam, Periya"
  },
  "dr. ambedkar arts & science college, sreesailam, periya": {
    "id": "352",
    "code": "352",
    "name": "Dr. Ambedkar Arts and Science College, Periya",
    "clgRef": "Dr. Ambedkar Arts & Science College, Sreesailam, Periya"
  },
  "drambedkarartssciencecollegesreesailamperiya": {
    "id": "352",
    "code": "352",
    "name": "Dr. Ambedkar Arts and Science College, Periya",
    "clgRef": "Dr. Ambedkar Arts & Science College, Sreesailam, Periya"
  },
  "nest institute of humanities and basic sciences, karivellur": {
    "id": "390",
    "code": "390",
    "name": "NEST Institute of Humanities and Basic Sciences, Karivellur",
    "clgRef": "NEST Institute of Humanities and Basic Sciences, Karivellur, Kannur"
  },
  "nestinstituteofhumanitiesandbasicscienceskarivellur": {
    "id": "390",
    "code": "390",
    "name": "NEST Institute of Humanities and Basic Sciences, Karivellur",
    "clgRef": "NEST Institute of Humanities and Basic Sciences, Karivellur, Kannur"
  },
  "nest institute of humanities and basic sciences, karivellur, kannur": {
    "id": "390",
    "code": "390",
    "name": "NEST Institute of Humanities and Basic Sciences, Karivellur",
    "clgRef": "NEST Institute of Humanities and Basic Sciences, Karivellur, Kannur"
  },
  "nestinstituteofhumanitiesandbasicscienceskarivellurkannur": {
    "id": "390",
    "code": "390",
    "name": "NEST Institute of Humanities and Basic Sciences, Karivellur",
    "clgRef": "NEST Institute of Humanities and Basic Sciences, Karivellur, Kannur"
  },
  "college of applied science, cheemeni": {
    "id": "342",
    "code": "342",
    "name": "College of Applied Science, Cheemeni",
    "clgRef": "College of Applied Science, Cheemeni, Cheruvathur"
  },
  "collegeofappliedsciencecheemeni": {
    "id": "342",
    "code": "342",
    "name": "College of Applied Science, Cheemeni",
    "clgRef": "College of Applied Science, Cheemeni, Cheruvathur"
  },
  "college of applied science, cheemeni, cheruvathur": {
    "id": "342",
    "code": "342",
    "name": "College of Applied Science, Cheemeni",
    "clgRef": "College of Applied Science, Cheemeni, Cheruvathur"
  },
  "collegeofappliedsciencecheemenicheruvathur": {
    "id": "342",
    "code": "342",
    "name": "College of Applied Science, Cheemeni",
    "clgRef": "College of Applied Science, Cheemeni, Cheruvathur"
  },
  "lourde institute of science and technology": {
    "id": "429",
    "code": "429",
    "name": "Lourde Institute of Science and Technology",
    "clgRef": "Lourde Institute of Science and Technology, Taliparamba"
  },
  "lourdeinstituteofscienceandtechnology": {
    "id": "429",
    "code": "429",
    "name": "Lourde Institute of Science and Technology",
    "clgRef": "Lourde Institute of Science and Technology, Taliparamba"
  },
  "lourde institute of science and technology, taliparamba": {
    "id": "429",
    "code": "429",
    "name": "Lourde Institute of Science and Technology",
    "clgRef": "Lourde Institute of Science and Technology, Taliparamba"
  },
  "lourdeinstituteofscienceandtechnologytaliparamba": {
    "id": "429",
    "code": "429",
    "name": "Lourde Institute of Science and Technology",
    "clgRef": "Lourde Institute of Science and Technology, Taliparamba"
  },
  "de paul arts and science college, edathotty": {
    "id": "349",
    "code": "349",
    "name": "De Paul Arts and Science College, Edathotty",
    "clgRef": "De Paul Arts & Science College, Edathotty, Kakkayangad P.O, Iritty, Kannur."
  },
  "depaulartsandsciencecollegeedathotty": {
    "id": "349",
    "code": "349",
    "name": "De Paul Arts and Science College, Edathotty",
    "clgRef": "De Paul Arts & Science College, Edathotty, Kakkayangad P.O, Iritty, Kannur."
  },
  "de paul arts & science college, edathotty, kakkayangad p.o, iritty, kannur.": {
    "id": "349",
    "code": "349",
    "name": "De Paul Arts and Science College, Edathotty",
    "clgRef": "De Paul Arts & Science College, Edathotty, Kakkayangad P.O, Iritty, Kannur."
  },
  "depaulartssciencecollegeedathottykakkayangadpoirittykannur": {
    "id": "349",
    "code": "349",
    "name": "De Paul Arts and Science College, Edathotty",
    "clgRef": "De Paul Arts & Science College, Edathotty, Kakkayangad P.O, Iritty, Kannur."
  },
  "sharaf arts and science college, padne": {
    "id": "405",
    "code": "405",
    "name": "Sharaf Arts and Science College, Padne",
    "clgRef": "Sharaf Arts & Science College, Padanne, Kasargod"
  },
  "sharafartsandsciencecollegepadne": {
    "id": "405",
    "code": "405",
    "name": "Sharaf Arts and Science College, Padne",
    "clgRef": "Sharaf Arts & Science College, Padanne, Kasargod"
  },
  "sharaf arts & science college, padanne, kasargod": {
    "id": "405",
    "code": "405",
    "name": "Sharaf Arts and Science College, Padne",
    "clgRef": "Sharaf Arts & Science College, Padanne, Kasargod"
  },
  "sharafartssciencecollegepadannekasargod": {
    "id": "405",
    "code": "405",
    "name": "Sharaf Arts and Science College, Padne",
    "clgRef": "Sharaf Arts & Science College, Padanne, Kasargod"
  },
  "wings arts & science college, padanna": {
    "id": "425",
    "code": "425",
    "name": "Wings Arts & Science College, Padanna",
    "clgRef": "Wings Arts & Science College Padanna,Hosdurg,Kasargod"
  },
  "wingsartssciencecollegepadanna": {
    "id": "425",
    "code": "425",
    "name": "Wings Arts & Science College, Padanna",
    "clgRef": "Wings Arts & Science College Padanna,Hosdurg,Kasargod"
  },
  "wings arts & science college padanna,hosdurg,kasargod": {
    "id": "425",
    "code": "425",
    "name": "Wings Arts & Science College, Padanna",
    "clgRef": "Wings Arts & Science College Padanna,Hosdurg,Kasargod"
  },
  "wingsartssciencecollegepadannahosdurgkasargod": {
    "id": "425",
    "code": "425",
    "name": "Wings Arts & Science College, Padanna",
    "clgRef": "Wings Arts & Science College Padanna,Hosdurg,Kasargod"
  },
  "college of applied science, pattuvam": {
    "id": "345",
    "code": "345",
    "name": "College of Applied Science, Pattuvam",
    "clgRef": "College of Applied Science,Kayyamthadam,Ariyil P.O,Pattuvam,Taliparamba"
  },
  "collegeofappliedsciencepattuvam": {
    "id": "345",
    "code": "345",
    "name": "College of Applied Science, Pattuvam",
    "clgRef": "College of Applied Science,Kayyamthadam,Ariyil P.O,Pattuvam,Taliparamba"
  },
  "college of applied science,kayyamthadam,ariyil p.o,pattuvam,taliparamba": {
    "id": "345",
    "code": "345",
    "name": "College of Applied Science, Pattuvam",
    "clgRef": "College of Applied Science,Kayyamthadam,Ariyil P.O,Pattuvam,Taliparamba"
  },
  "collegeofappliedsciencekayyamthadamariyilpopattuvamtaliparamba": {
    "id": "345",
    "code": "345",
    "name": "College of Applied Science, Pattuvam",
    "clgRef": "College of Applied Science,Kayyamthadam,Ariyil P.O,Pattuvam,Taliparamba"
  },
  "p.k.k.m. college of applied science ,mananthavady": {
    "id": "399",
    "code": "399",
    "name": "P.K.K.M. College of Applied Science ,Mananthavady",
    "clgRef": "P.K.K.M. College of Applied Science, Mananthavady"
  },
  "pkkmcollegeofappliedsciencemananthavady": {
    "id": "399",
    "code": "399",
    "name": "P.K.K.M. College of Applied Science ,Mananthavady",
    "clgRef": "P.K.K.M. College of Applied Science, Mananthavady"
  },
  "p.k.k.m. college of applied science, mananthavady": {
    "id": "399",
    "code": "399",
    "name": "P.K.K.M. College of Applied Science ,Mananthavady",
    "clgRef": "P.K.K.M. College of Applied Science, Mananthavady"
  },
  "sree narayana guru college of arts and science, iritty": {
    "id": "413",
    "code": "413",
    "name": "Sree Narayana Guru College of Arts and Science, Iritty",
    "clgRef": "Sree Narayana Guru College of Arts & Science, Iritty, Kannur"
  },
  "sreenarayanagurucollegeofartsandscienceiritty": {
    "id": "413",
    "code": "413",
    "name": "Sree Narayana Guru College of Arts and Science, Iritty",
    "clgRef": "Sree Narayana Guru College of Arts & Science, Iritty, Kannur"
  },
  "sree narayana guru college of arts & science, iritty, kannur": {
    "id": "413",
    "code": "413",
    "name": "Sree Narayana Guru College of Arts and Science, Iritty",
    "clgRef": "Sree Narayana Guru College of Arts & Science, Iritty, Kannur"
  },
  "sreenarayanagurucollegeofartsscienceirittykannur": {
    "id": "413",
    "code": "413",
    "name": "Sree Narayana Guru College of Arts and Science, Iritty",
    "clgRef": "Sree Narayana Guru College of Arts & Science, Iritty, Kannur"
  },
  "college of applied science, koothuparamba": {
    "id": "343",
    "code": "343",
    "name": "College of Applied Science, Koothuparamba",
    "clgRef": "College of Applied Science, Kuthuparamba P.O., Kannur"
  },
  "collegeofappliedsciencekoothuparamba": {
    "id": "343",
    "code": "343",
    "name": "College of Applied Science, Koothuparamba",
    "clgRef": "College of Applied Science, Kuthuparamba P.O., Kannur"
  },
  "college of applied science, kuthuparamba p.o., kannur": {
    "id": "343",
    "code": "343",
    "name": "College of Applied Science, Koothuparamba",
    "clgRef": "College of Applied Science, Kuthuparamba P.O., Kannur"
  },
  "collegeofappliedsciencekuthuparambapokannur": {
    "id": "343",
    "code": "343",
    "name": "College of Applied Science, Koothuparamba",
    "clgRef": "College of Applied Science, Kuthuparamba P.O., Kannur"
  },
  "college of applied science, pinarayi": {
    "id": "331",
    "code": "331",
    "name": "College of Applied Science, Pinarayi",
    "clgRef": "College of Applied Science, Pinarayi, Kannur"
  },
  "collegeofappliedsciencepinarayi": {
    "id": "331",
    "code": "331",
    "name": "College of Applied Science, Pinarayi",
    "clgRef": "College of Applied Science, Pinarayi, Kannur"
  },
  "college of applied science, pinarayi, kannur": {
    "id": "331",
    "code": "331",
    "name": "College of Applied Science, Pinarayi",
    "clgRef": "College of Applied Science, Pinarayi, Kannur"
  },
  "collegeofappliedsciencepinarayikannur": {
    "id": "331",
    "code": "331",
    "name": "College of Applied Science, Pinarayi",
    "clgRef": "College of Applied Science, Pinarayi, Kannur"
  },
  "mar thoma college for the hearing impaired, cherkala": {
    "id": "376",
    "code": "376",
    "name": "Mar Thoma College for the Hearing Impaired, Cherkala",
    "clgRef": "Marthoma College for the Hearing Impaired, Cherkala, Kasargod"
  },
  "marthomacollegeforthehearingimpairedcherkala": {
    "id": "376",
    "code": "376",
    "name": "Mar Thoma College for the Hearing Impaired, Cherkala",
    "clgRef": "Marthoma College for the Hearing Impaired, Cherkala, Kasargod"
  },
  "marthoma college for the hearing impaired, cherkala, kasargod": {
    "id": "376",
    "code": "376",
    "name": "Mar Thoma College for the Hearing Impaired, Cherkala",
    "clgRef": "Marthoma College for the Hearing Impaired, Cherkala, Kasargod"
  },
  "marthomacollegeforthehearingimpairedcherkalakasargod": {
    "id": "376",
    "code": "376",
    "name": "Mar Thoma College for the Hearing Impaired, Cherkala",
    "clgRef": "Marthoma College for the Hearing Impaired, Cherkala, Kasargod"
  },
  "mvr institute of life science & research studies": {
    "id": "384",
    "code": "384",
    "name": "MVR Institute of Life Science & Research Studies",
    "clgRef": "MVR Institute of Life Science & Research Studies, Parassinikadavu, Kannur"
  },
  "mvrinstituteoflifescienceresearchstudies": {
    "id": "384",
    "code": "384",
    "name": "MVR Institute of Life Science & Research Studies",
    "clgRef": "MVR Institute of Life Science & Research Studies, Parassinikadavu, Kannur"
  },
  "mvr institute of life science & research studies, parassinikadavu, kannur": {
    "id": "384",
    "code": "384",
    "name": "MVR Institute of Life Science & Research Studies",
    "clgRef": "MVR Institute of Life Science & Research Studies, Parassinikadavu, Kannur"
  },
  "mvrinstituteoflifescienceresearchstudiesparassinikadavukannur": {
    "id": "384",
    "code": "384",
    "name": "MVR Institute of Life Science & Research Studies",
    "clgRef": "MVR Institute of Life Science & Research Studies, Parassinikadavu, Kannur"
  },
  "college for costume & fashion designing, under iiht-kannur": {
    "id": "335",
    "code": "335",
    "name": "College for Costume & Fashion Designing, under IIHT-Kannur",
    "clgRef": "College for Costume and Fashion Designing under IIHT, Thottada P O, Kannur"
  },
  "collegeforcostumefashiondesigningunderiihtkannur": {
    "id": "335",
    "code": "335",
    "name": "College for Costume & Fashion Designing, under IIHT-Kannur",
    "clgRef": "College for Costume and Fashion Designing under IIHT, Thottada P O, Kannur"
  },
  "college for costume and fashion designing under iiht, thottada p o, kannur": {
    "id": "335",
    "code": "335",
    "name": "College for Costume & Fashion Designing, under IIHT-Kannur",
    "clgRef": "College for Costume and Fashion Designing under IIHT, Thottada P O, Kannur"
  },
  "collegeforcostumeandfashiondesigningunderiihtthottadapokannur": {
    "id": "335",
    "code": "335",
    "name": "College for Costume & Fashion Designing, under IIHT-Kannur",
    "clgRef": "College for Costume and Fashion Designing under IIHT, Thottada P O, Kannur"
  },
  "kerala institute of hospitality management ,thalassery": {
    "id": "366",
    "code": "366",
    "name": "Kerala Institute Of Hospitality Management ,Thalassery",
    "clgRef": "Kerala Institute of Hospitality Management update the data"
  },
  "keralainstituteofhospitalitymanagementthalassery": {
    "id": "366",
    "code": "366",
    "name": "Kerala Institute Of Hospitality Management ,Thalassery",
    "clgRef": "Kerala Institute of Hospitality Management update the data"
  },
  "kerala institute of hospitality management update the data": {
    "id": "366",
    "code": "366",
    "name": "Kerala Institute Of Hospitality Management ,Thalassery",
    "clgRef": "Kerala Institute of Hospitality Management update the data"
  },
  "keralainstituteofhospitalitymanagementupdatethedata": {
    "id": "366",
    "code": "366",
    "name": "Kerala Institute Of Hospitality Management ,Thalassery",
    "clgRef": "Kerala Institute of Hospitality Management update the data"
  },
  "govtcollegekasaragod": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "govt college kasaragod": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "govt. college kasaragod": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "govtcollegekasargod": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "govt college kasargod": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "govt. college kasargod": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "govt. college kasaragod, kasaragod": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "govtcollegekasaragodkasaragod": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "government college kasaragod": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "governmentcollegekasaragod": {
    "id": "358",
    "code": "358",
    "name": "Govt College Kasargod, Kasargod",
    "clgRef": "Govt College Kasargod, Kasargod"
  },
  "govt college mananthavady": {
    "id": "359",
    "code": "359",
    "name": "Govt College, Mananthavady",
    "clgRef": "Govt. College, Mananthavadi,Nalloornad P.O, Wayanad"
  },
  "govt. college mananthavady": {
    "id": "359",
    "code": "359",
    "name": "Govt College, Mananthavady",
    "clgRef": "Govt. College, Mananthavadi,Nalloornad P.O, Wayanad"
  },
  "govt college mananthavady wayanad": {
    "id": "359",
    "code": "359",
    "name": "Govt College, Mananthavady",
    "clgRef": "Govt. College, Mananthavadi,Nalloornad P.O, Wayanad"
  },
  "govtbrennencollege": {
    "id": "330",
    "code": "330",
    "name": "Government Brennen College, Thalassery",
    "clgRef": "Government Brennen College, Thalassery, Kannur"
  },
  "govtbrennencollegethalassery": {
    "id": "330",
    "code": "330",
    "name": "Government Brennen College, Thalassery",
    "clgRef": "Government Brennen College, Thalassery, Kannur"
  },
  "govt. brennen college, thalassery": {
    "id": "330",
    "code": "330",
    "name": "Government Brennen College, Thalassery",
    "clgRef": "Government Brennen College, Thalassery, Kannur"
  },
  "governmentbrennencollege": {
    "id": "330",
    "code": "330",
    "name": "Government Brennen College, Thalassery",
    "clgRef": "Government Brennen College, Thalassery, Kannur"
  },
  "government brennen college": {
    "id": "330",
    "code": "330",
    "name": "Government Brennen College, Thalassery",
    "clgRef": "Government Brennen College, Thalassery, Kannur"
  },
  "kmmgovtwomenscollege": {
    "id": "368",
    "code": "368",
    "name": "K.M.M Govt Women's College, Kannur",
    "clgRef": "K.M.M. Govt. Women's College, Kannur"
  },
  "k.m.m. govt women's college": {
    "id": "368",
    "code": "368",
    "name": "K.M.M Govt Women's College, Kannur",
    "clgRef": "K.M.M. Govt. Women's College, Kannur"
  },
  "payyannurcollege": {
    "id": "395",
    "code": "395",
    "name": "Payyannur College, Payyannur",
    "clgRef": "Payyannur College, Payyannur P, O., Edat, Kannur"
  },
  "payyannur college": {
    "id": "395",
    "code": "395",
    "name": "Payyannur College, Payyannur",
    "clgRef": "Payyannur College, Payyannur P, O., Edat, Kannur"
  },
  "sir syed college, taliparamba": {
    "id": "407",
    "code": "407",
    "name": "Sir Syed College,Taliparamba",
    "clgRef": "Sir Syed College, Taliparamba, Kannur"
  },
  "sirsyedcollege": {
    "id": "407",
    "code": "407",
    "name": "Sir Syed College,Taliparamba",
    "clgRef": "Sir Syed College, Taliparamba, Kannur"
  },
  "nirmalagiricollege": {
    "id": "214",
    "code": "214",
    "name": "Nirmalagiri College, Kuthuparamba",
    "clgRef": "Nirmalagiri College, Kuthuparamba, Kannur"
  }
};

export const TARGET_COLUMNS = [
  'Name',
  'Gender',
  'Mobile',
  'Email',
  'username',
  'dob',
  'Date of Birth (DD/MM/YY)',
  'AadhaarNumber',
  'ABCId',
  'CountryId',
  'CountryName',
  'corrStateId',
  'corrStateName',
  'corrAddress',
  'corrCity',
  'corrPin',
  'categoryId',
  'categoryName',
  'CasteId',
  'Caste',
  'religionId',
  'religion',
  'PGM Name',
  'workFlowId',
  'Program Name',
  'ProgramCode',
  'CLG NAME',
  'CollegeId',
  'CollegeCode',
  'College Name',
  'QualificationFacultyId',
  'QualificationName',
  'QualificationSpecializationId',
  'Stream',
  'CertificateNumber',
  'NoOfAttempts',
  'MarksObtained',
  'Percentage',
  'MarksOutOf',
  'CGPA',
  'SeatNumber',
  '',
  'Result Date ',
  'ResultStatus'
];


export const LOOKUP_TAB_CONFIG = [
  {
    key: 'program',
    label: 'Programmes',
    type: 'program',
    nameHeader: 'Programme Name (Reference)',
    idHeader: 'ProgramCode / workFlowId',
    nameLabel: 'Programme Name (Reference)',
    idLabel: 'Program Details',
    description: 'Admission Portal Programme Name ↔ ProgramCode ↔ workFlowId ↔ Our Portal Programme Name ↔ Programme Terms (1–10)'
  },
  {
    key: 'college',
    label: 'Colleges',
    type: 'college',
    nameHeader: 'College Name',
    idHeader: 'CollegeId / CollegeCode',
    nameLabel: 'College Name',
    idLabel: 'College Details',
    description: 'CollegeId ↔ CollegeCode ↔ College Name ↔ CLG Name'
  },
  {
    key: 'category',
    label: 'Categories',
    type: 'simple',
    nameHeader: 'categoryName',
    idHeader: 'categoryId',
    nameLabel: 'Category Name',
    idLabel: 'Category ID',
    description: 'Social and reservation categories (e.g., SEBC-Muslim -> 10, Scheduled Castes -> 2, General -> 1)'
  },
  {
    key: 'caste',
    label: 'Castes',
    nameHeader: 'Caste',
    idHeader: 'CasteId',
    nameLabel: 'Caste',
    idLabel: 'Caste ID',
    description: 'Community & caste classifications (e.g., Mukkuvan -> 320, Thiyyas -> 169, Mappila -> 168)'
  },
  {
    key: 'religion',
    label: 'Religions',
    nameHeader: 'religion',
    idHeader: 'religionId',
    nameLabel: 'Religion',
    idLabel: 'Religion ID',
    description: 'Religion codes (e.g., Hindu -> 1, Islam -> 2, Christian -> 3, Others -> 5)'
  },
  {
    key: 'country',
    label: 'Countries',
    nameHeader: 'CountryName',
    idHeader: 'CountryId',
    nameLabel: 'Country Name',
    idLabel: 'Country ID',
    description: 'Nationality & country of origin (e.g., Indian / India -> 107, Nepal -> 108)'
  },
  {
    key: 'state',
    label: 'States',
    nameHeader: 'corrStateName',
    idHeader: 'corrStateId',
    nameLabel: 'State Name',
    idLabel: 'State ID',
    description: 'State of correspondence (e.g., Kerala -> 18, Karnataka -> 17, Tamil Nadu -> 31)'
  },
  {
    key: 'qualification',
    label: 'Qualifications',
    nameHeader: 'QualificationName',
    idHeader: 'QualificationFacultyId',
    nameLabel: 'Qualification Name',
    idLabel: 'Faculty ID',
    description: 'Qualifying boards & examinations (e.g., HSE - Kerala -> 2, CBSE -> 2, Others -> 7)'
  },
  {
    key: 'stream',
    label: 'Streams',
    nameHeader: 'Stream',
    idHeader: 'QualificationSpecializationId',
    nameLabel: 'Stream Name',
    idLabel: 'Specialization ID',
    description: 'Academic streams / groups (e.g., Science -> 1, Commerce -> 2, Humanities -> 3)'
  }
];

export const DEFAULT_LOOKUP_DATA = {
  program: KANNUR_PROGRAMMES,
  college: KANNUR_COLLEGES,
  category: [
    { name: 'SEBC-Other Backward Hindu', id: '10' },
    { name: 'SEBC-Muslim', id: '10' },
    { name: 'SEBC-Ezhava/Thiyya/Billava', id: '10' },
    { name: 'Scheduled Castes', id: '2' },
    { name: 'General', id: '1' },
    { name: 'EWS', id: '1' },
    { name: 'Scheduled Tribes', id: '3' },
    { name: 'SEBC-Latin Catholic(LC)', id: '10' }
  ],
  caste: [
  {
    "name": "Adi Karnataka",
    "id": "223"
  },
  {
    "name": "Adiyan",
    "id": "328"
  },
  {
    "name": "Agasa",
    "id": "2"
  },
  {
    "name": "Andhuru Nair",
    "id": "183"
  },
  {
    "name": "Arayan",
    "id": "6"
  },
  {
    "name": "Arunthathiyar",
    "id": "225"
  },
  {
    "name": "Arya",
    "id": "10"
  },
  {
    "name": "Asari",
    "id": "11"
  },
  {
    "name": "Baira",
    "id": "227"
  },
  {
    "name": "Bakuda",
    "id": "228"
  },
  {
    "name": "Bestha",
    "id": "15"
  },
  {
    "name": "Bhandari or Bhondari",
    "id": "16"
  },
  {
    "name": "Bharathar(Other than Parathar)",
    "id": "230"
  },
  {
    "name": "Billava",
    "id": "312"
  },
  {
    "name": "Bovies",
    "id": "17"
  },
  {
    "name": "Chakkiliyan",
    "id": "231"
  },
  {
    "name": "Chaliya",
    "id": "22"
  },
  {
    "name": "Cheramar",
    "id": "238"
  },
  {
    "name": "Cheruman",
    "id": "239"
  },
  {
    "name": "Chetty/Chetties",
    "id": "313"
  },
  {
    "name": "Converts from Scheduled Castes to Christianity",
    "id": "314"
  },
  {
    "name": "Devadiga",
    "id": "26"
  },
  {
    "name": "Devanga",
    "id": "27"
  },
  {
    "name": "Dheevara",
    "id": "28"
  },
  {
    "name": "Eruman",
    "id": "31"
  },
  {
    "name": "Ezhava",
    "id": "169"
  },
  {
    "name": "Ezhavas",
    "id": "316"
  },
  {
    "name": "Ezhuthachan",
    "id": "33"
  },
  {
    "name": "Ganaka",
    "id": "35"
  },
  {
    "name": "Gatti",
    "id": "38"
  },
  {
    "name": "General",
    "id": "393"
  },
  {
    "name": "Gowda",
    "id": "40"
  },
  {
    "name": "Hegde",
    "id": "42"
  },
  {
    "name": "Hindu Nadar",
    "id": "43"
  },
  {
    "name": "Irivavan",
    "id": "192"
  },
  {
    "name": "Irular",
    "id": "334"
  },
  {
    "name": "Islam",
    "id": "323"
  },
  {
    "name": "Jogi",
    "id": "50"
  },
  {
    "name": "Kadar (Wayanad Kadar)",
    "id": "336"
  },
  {
    "name": "Kalladi",
    "id": "247"
  },
  {
    "name": "Kammalas",
    "id": "59"
  },
  {
    "name": "Kanakkan",
    "id": "248"
  },
  {
    "name": "Kanisan",
    "id": "63"
  },
  {
    "name": "Kaniyan",
    "id": "65"
  },
  {
    "name": "Kannian",
    "id": "69"
  },
  {
    "name": "Karimpalan",
    "id": "339"
  },
  {
    "name": "Karuvan",
    "id": "72"
  },
  {
    "name": "Kattunayakan",
    "id": "340"
  },
  {
    "name": "Kavara",
    "id": "249"
  },
  {
    "name": "Kavuthiyan",
    "id": "74"
  },
  {
    "name": "Kitaran",
    "id": "79"
  },
  {
    "name": "Kollan",
    "id": "81"
  },
  {
    "name": "Koraga",
    "id": "343"
  },
  {
    "name": "Koteyar",
    "id": "320"
  },
  {
    "name": "Kottar Chetties",
    "id": "321"
  },
  {
    "name": "Kudiya",
    "id": "344"
  },
  {
    "name": "Kudumbi",
    "id": "85"
  },
  {
    "name": "Kulala",
    "id": "86"
  },
  {
    "name": "Kulalan",
    "id": "196"
  },
  {
    "name": "Kurava",
    "id": "254"
  },
  {
    "name": "Kuravan",
    "id": "255"
  },
  {
    "name": "Kurichchan (Kurichiyan)",
    "id": "347"
  },
  {
    "name": "Kuruman",
    "id": "348"
  },
  {
    "name": "Kurumans",
    "id": "349"
  },
  {
    "name": "Kusavan",
    "id": "90"
  },
  {
    "name": "Latin Catholics",
    "id": "322"
  },
  {
    "name": "Maila",
    "id": "257"
  },
  {
    "name": "Mala Vettuvan",
    "id": "358"
  },
  {
    "name": "Malayan",
    "id": "205"
  },
  {
    "name": "Malayarayar",
    "id": "365"
  },
  {
    "name": "Maniyani",
    "id": "95"
  },
  {
    "name": "Mannan",
    "id": "259"
  },
  {
    "name": "Mappila",
    "id": "323"
  },
  {
    "name": "Maratis of HosdurgTaluk",
    "id": "96"
  },
  {
    "name": "Maratis of Kasaragod and hosdurg Taluk",
    "id": "367"
  },
  {
    "name": "Maravan (Maravar)",
    "id": "97"
  },
  {
    "name": "Maruthuvar",
    "id": "98"
  },
  {
    "name": "Mavilan",
    "id": "368"
  },
  {
    "name": "Melakudi",
    "id": "369"
  },
  {
    "name": "Moger (Other than Mogeyar)",
    "id": "261"
  },
  {
    "name": "Mokaya",
    "id": "208"
  },
  {
    "name": "Moosari",
    "id": "108"
  },
  {
    "name": "Mukaya",
    "id": "109"
  },
  {
    "name": "Mukhari",
    "id": "110"
  },
  {
    "name": "Mukkuvan",
    "id": "111"
  },
  {
    "name": "Mundala",
    "id": "263"
  },
  {
    "name": "Muslim",
    "id": "168"
  },
  {
    "name": "Muslims",
    "id": "323"
  },
  {
    "name": "Muvari",
    "id": "112"
  },
  {
    "name": "Nadar belonging to Christian religious denominations other than SIUC",
    "id": "324"
  },
  {
    "name": "Naicken",
    "id": "113"
  },
  {
    "name": "Nair",
    "id": "1"
  },
  {
    "name": "Nalkadaya",
    "id": "265"
  },
  {
    "name": "Not Mentioned",
    "id": "393"
  },
  {
    "name": "Other",
    "id": "268"
  },
  {
    "name": "Padmasali",
    "id": "120"
  },
  {
    "name": "Paniyan",
    "id": "383"
  },
  {
    "name": "Paravan",
    "id": "277"
  },
  {
    "name": "Paraya",
    "id": "278"
  },
  {
    "name": "Parayan",
    "id": "279"
  },
  {
    "name": "Pathiyan",
    "id": "281"
  },
  {
    "name": "Perumannan",
    "id": "282"
  },
  {
    "name": "Perumkollen",
    "id": "129"
  },
  {
    "name": "Pulaya",
    "id": "284"
  },
  {
    "name": "Pulayan",
    "id": "286"
  },
  {
    "name": "Pulluvan",
    "id": "288"
  },
  {
    "name": "Rajapuri",
    "id": "131"
  },
  {
    "name": "Sadhu Chetty",
    "id": "132"
  },
  {
    "name": "Saliyas",
    "id": "136"
  },
  {
    "name": "Sambava",
    "id": "293"
  },
  {
    "name": "Scheduled Tribes (Lakshadweep)",
    "id": "393"
  },
  {
    "name": "Sidhanar",
    "id": "298"
  },
  {
    "name": "SIUC",
    "id": "326"
  },
  {
    "name": "Thandan",
    "id": "301"
  },
  {
    "name": "Thattan",
    "id": "144"
  },
  {
    "name": "Thiyya",
    "id": "169"
  },
  {
    "name": "Thiyyas",
    "id": "327"
  },
  {
    "name": "Thiyyas (who are known as Thandan, in the erstwhile Cochin and Malabar areas)",
    "id": "327"
  },
  {
    "name": "Uraly",
    "id": "391"
  },
  {
    "name": "Vakkaliga",
    "id": "155"
  },
  {
    "name": "Valan",
    "id": "157"
  },
  {
    "name": "Valluvan",
    "id": "304"
  },
  {
    "name": "Vanika Vaisya",
    "id": "160"
  },
  {
    "name": "Vaniya",
    "id": "161"
  },
  {
    "name": "Vaniyan",
    "id": "162"
  },
  {
    "name": "Vannan",
    "id": "305"
  },
  {
    "name": "Vannathan",
    "id": "163"
  },
  {
    "name": "Veera Saivas",
    "id": "164"
  },
  {
    "name": "Velan",
    "id": "306"
  },
  {
    "name": "Veluthedan",
    "id": "166"
  },
  {
    "name": "Veluthedathu Nair",
    "id": "167"
  },
  {
    "name": "Vetta Kuruman",
    "id": "392"
  },
  {
    "name": "Vettuvan",
    "id": "308"
  },
  {
    "name": "Vilakkathalavan",
    "id": "169"
  },
  {
    "name": "Vilakkithala Nair",
    "id": "170"
  },
  {
    "name": "Viswakarmas",
    "id": "175"
  },
  {
    "name": "WynadanChetty",
    "id": "176"
  },
  {
    "name": "Yadava",
    "id": "177"
  },
  {
    "name": "Yogi",
    "id": "180"
  }
],
  religion: [
    { name: 'Hindu', id: '1' },
    { name: 'Islam', id: '2' },
    { name: 'Christian', id: '3' },
    { name: 'Others', id: '5' }
  ],
  country: [
    { name: 'Indian', id: '107' },
    { name: 'India', id: '107' },
    { name: 'Nepal', id: '108' },
    { name: 'Bhutan', id: '109' },
    { name: 'Others', id: '999' }
  ],
  state: [
    { name: 'Kerala', id: '18' },
    { name: 'Karnataka', id: '17' },
    { name: 'Tamil Nadu', id: '31' },
    { name: 'Maharashtra', id: '20' },
    { name: 'Lakshadweep', id: '19' },
    { name: 'Andhra Pradesh', id: '2' },
    { name: 'Telangana', id: '32' },
    { name: 'Delhi', id: '10' },
    { name: 'Manipur', id: '21' },
    { name: 'Goa', id: '11' },
    { name: 'Gujarat', id: '12' },
    { name: 'Haryana', id: '13' },
    { name: 'Himachal Pradesh', id: '14' },
    { name: 'Jammu & Kashmir', id: '15' },
    { name: 'Jharkhand', id: '16' },
    { name: 'Madhya Pradesh', id: '19' },
    { name: 'Meghalaya', id: '22' },
    { name: 'Mizoram', id: '23' },
    { name: 'Nagaland', id: '24' },
    { name: 'Odisha', id: '25' },
    { name: 'Punjab', id: '26' },
    { name: 'Rajasthan', id: '27' },
    { name: 'Sikkim', id: '28' },
    { name: 'Tripura', id: '29' },
    { name: 'Uttar Pradesh', id: '33' },
    { name: 'Uttarakhand', id: '34' },
    { name: 'West Bengal', id: '35' },
    { name: 'Assam', id: '4' },
    { name: 'Bihar', id: '5' },
    { name: 'Chhattisgarh', id: '7' },
    { name: 'Chandigarh', id: '6' },
    { name: 'Puducherry', id: '25' },
    { name: 'Andaman and Nicobar Islands', id: '1' },
    { name: 'Ladakh', id: '37' }
  ],
  qualification: [
    { name: 'HSE - Kerala', id: '2' },
    { name: 'CBSE', id: '2' },
    { name: 'VHSE - Kerala/HSE NSQF', id: '2' },
    { name: 'ISC', id: '2' },
    { name: 'Others', id: '7' }
  ],
  stream: [
    { name: 'Commerce', id: '2' },
    { name: 'Humanities', id: '3' },
    { name: 'Science', id: '1' }
  ]
};

export function normalizeLookupKey(str) {
  return String(str || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

export function buildLookupMaps(lookupData) {
  const maps = {
    programByName: {},
    programByCode: {},
    programById: {},
    collegeByName: {},
    collegeByCode: {},
    collegeById: {},
    categoryByName: {},
    categoryById: {},
    casteByName: {},
    casteById: {},
    religionByName: {},
    religionById: {},
    countryByName: {},
    countryById: {},
    stateByName: {},
    stateById: {},
    qualificationByName: {},
    qualificationById: {},
    streamByName: {},
    streamById: {}
  };

  const populateSimple = (list, byName, byId) => {
    if (!Array.isArray(list)) return;
    for (const item of list) {
      if (!item) continue;
      const name = String(item.name || '').trim();
      const id = String(item.id !== undefined && item.id !== null ? item.id : '').trim();
      if (name) {
        byName[name.toLowerCase()] = { id, name };
        byName[normalizeLookupKey(name)] = { id, name };
      }
      if (id) {
        byId[id] = { id, name };
      }
    }
  };

  const data = lookupData || DEFAULT_LOOKUP_DATA;

  // Populate Programmes (prefer newer Admission Year when indexing bare pgmName)
  if (Array.isArray(data.program)) {
    const normalizedPrograms = data.program
      .filter(Boolean)
      .map(normalizeProgramEntry)
      .sort((a, b) => Number(a.admissionYear || 0) - Number(b.admissionYear || 0));

    for (const entry of normalizedPrograms) {
      const { pgmName, admissionYear, code, workflowId, portalProgramName, termDetails, name } = entry;
      const defaultYear = termDetails[0]?.year || '';
      const defaultTerm = termDetails[0]?.term || '';
      const indexedDefault = { ...entry, programYear: defaultYear, programTerm: defaultTerm };
      if (pgmName) {
        maps.programByName[pgmName.toLowerCase()] = indexedDefault;
        maps.programByName[normalizeLookupKey(pgmName)] = indexedDefault;
        if (admissionYear) {
          maps.programByName[`${pgmName.toLowerCase()}::${admissionYear}`] = indexedDefault;
          maps.programByName[`${pgmName.toLowerCase()} ${admissionYear}`] = indexedDefault;
          maps.programByName[`${pgmName.toLowerCase()} (${admissionYear})`] = indexedDefault;
          maps.programByName[`${normalizeLookupKey(pgmName)}${admissionYear}`] = indexedDefault;
        }
      }
      if (portalProgramName) {
        maps.programByName[portalProgramName.toLowerCase()] = indexedDefault;
        maps.programByName[normalizeLookupKey(portalProgramName)] = indexedDefault;
      }
      for (const td of termDetails) {
        const termEntry = td.name === name
          ? { ...entry, programYear: td.year, programTerm: td.term }
          : { ...entry, name: td.name, programYear: td.year, programTerm: td.term };
        maps.programByName[td.name.toLowerCase()] = termEntry;
        maps.programByName[normalizeLookupKey(td.name)] = termEntry;
      }
      if (code) {
        maps.programByCode[code.toLowerCase()] = indexedDefault;
        maps.programByCode[code] = indexedDefault;
        if (admissionYear) {
          maps.programByCode[`${code.toLowerCase()}::${admissionYear}`] = indexedDefault;
        }
      }
      if (workflowId) {
        maps.programById[workflowId] = indexedDefault;
      }
    }
  }

  // Populate Colleges
  if (Array.isArray(data.college)) {
    for (const c of data.college) {
      if (!c) continue;
      const id = String(c.id !== undefined && c.id !== null ? c.id : '').trim();
      const code = String(c.code !== undefined && c.code !== null ? c.code : '').trim();
      const name = String(c.name || '').trim();
      const clgRef = String(c.clgRef || '').trim();
      const entry = { id, code, name, clgRef };
      if (name) {
        maps.collegeByName[name.toLowerCase()] = entry;
        maps.collegeByName[normalizeLookupKey(name)] = entry;
      }
      if (clgRef) {
        maps.collegeByName[clgRef.toLowerCase()] = entry;
        maps.collegeByName[normalizeLookupKey(clgRef)] = entry;
      }
      if (code) {
        maps.collegeByCode[code] = entry;
        maps.collegeByCode[code.toLowerCase()] = entry;
      }
      if (id) {
        maps.collegeById[id] = entry;
      }
    }

    // Also populate legacy code and spelling aliases from COLLEGE_LOOKUP into maps
    for (const [aliasKey, aliasEntry] of Object.entries(COLLEGE_LOOKUP)) {
      if (!maps.collegeByName[aliasKey]) maps.collegeByName[aliasKey] = aliasEntry;
      if (!maps.collegeByCode[aliasKey]) maps.collegeByCode[aliasKey] = aliasEntry;
    }
  }

  // Populate Simple Lookups
  populateSimple(data.category, maps.categoryByName, maps.categoryById);
  populateSimple(data.caste, maps.casteByName, maps.casteById);
  populateSimple(data.religion, maps.religionByName, maps.religionById);
  populateSimple(data.country, maps.countryByName, maps.countryById);
  populateSimple(data.state, maps.stateByName, maps.stateById);
  populateSimple(data.qualification, maps.qualificationByName, maps.qualificationById);
  populateSimple(data.stream, maps.streamByName, maps.streamById);

  return maps;
}

const LOOKUP_STORAGE_KEY_V2 = 'report_studio_custom_lookups_v2';
const LOOKUP_STORAGE_KEY_LEGACY = 'report_studio_custom_lookups';

const mergeWithDefaultLookups = (parsed) => {
  if (!parsed || typeof parsed !== 'object') return DEFAULT_LOOKUP_DATA;

  let mergedProgram = DEFAULT_LOOKUP_DATA.program;
  if (Array.isArray(parsed.program) && parsed.program.length > 0) {
    const savedByIdentity = new Map();
    for (const sp of parsed.program) {
      const idKey = getProgramIdentityKey(sp);
      if (idKey && !savedByIdentity.has(idKey)) savedByIdentity.set(idKey, sp);
    }
    const defaultIdentityKeys = new Set();
    const updatedDefaults = DEFAULT_LOOKUP_DATA.program.map(defP => {
      const idKey = getProgramIdentityKey(defP);
      defaultIdentityKeys.add(idKey);
      const savedP = savedByIdentity.get(idKey);
      if (!savedP) return defP;
      const hasMultiTerms = Array.isArray(savedP.terms) && savedP.terms.length > 1;
      if (savedP._edited || hasMultiTerms) {
        return { ...normalizeProgramEntry({ ...defP, ...savedP }), _edited: Boolean(savedP._edited) };
      }
      return defP;
    });

    const customPrograms = parsed.program
      .filter(p => {
        const idKey = getProgramIdentityKey(p);
        return Boolean(idKey) && !defaultIdentityKeys.has(idKey);
      })
      .map(p => ({ ...normalizeProgramEntry(p), _edited: Boolean(p?._edited) }));
    mergedProgram = [...updatedDefaults, ...customPrograms];
  }

  let mergedCollege = DEFAULT_LOOKUP_DATA.college;
  if (Array.isArray(parsed.college) && parsed.college.length > 0) {
    const savedById = new Map();
    for (const sc of parsed.college) {
      const sid = String(sc?.id || '').trim();
      if (sid && !savedById.has(sid)) savedById.set(sid, sc);
    }
    const updatedDefaultColleges = DEFAULT_LOOKUP_DATA.college.map(defC => {
      const savedC = savedById.get(String(defC.id || '').trim());
      if (savedC && savedC._edited) {
        return { ...defC, ...savedC };
      }
      return defC;
    });

    const defaultById = new Map(DEFAULT_LOOKUP_DATA.college.map(c => [String(c.id || '').trim(), c]));
    const defaultByCode = new Map(DEFAULT_LOOKUP_DATA.college.map(c => [String(c.code || '').trim(), c]));
    const defaultByName = new Map(DEFAULT_LOOKUP_DATA.college.map(c => [normalizeLookupKey(c.name), c]));
    const customColleges = parsed.college.filter(c => {
      const id = String(c.id || '').trim();
      const code = String(c.code || '').trim();
      const n = normalizeLookupKey(c.name);
      return (!id || !defaultById.has(id)) && (!code || !defaultByCode.has(code)) && (!n || !defaultByName.has(n));
    });
    mergedCollege = [...updatedDefaultColleges, ...customColleges];
  }

  return {
    program: mergedProgram,
    college: mergedCollege,
    category: Array.isArray(parsed.category) && parsed.category.length > 0 ? parsed.category : DEFAULT_LOOKUP_DATA.category,
    caste: Array.isArray(parsed.caste) && parsed.caste.length > 0 ? parsed.caste : DEFAULT_LOOKUP_DATA.caste,
    religion: Array.isArray(parsed.religion) && parsed.religion.length > 0 ? parsed.religion : DEFAULT_LOOKUP_DATA.religion,
    country: Array.isArray(parsed.country) && parsed.country.length > 0 ? parsed.country : DEFAULT_LOOKUP_DATA.country,
    state: Array.isArray(parsed.state) && parsed.state.length > 0 ? parsed.state : DEFAULT_LOOKUP_DATA.state,
    qualification: Array.isArray(parsed.qualification) && parsed.qualification.length > 0 ? parsed.qualification : DEFAULT_LOOKUP_DATA.qualification,
    stream: Array.isArray(parsed.stream) && parsed.stream.length > 0 ? parsed.stream : DEFAULT_LOOKUP_DATA.stream
  };
};

export function loadSavedLookups() {
  if (typeof window === 'undefined') return DEFAULT_LOOKUP_DATA;
  try {
    const raw = localStorage.getItem(LOOKUP_STORAGE_KEY_V2);
    if (!raw) return DEFAULT_LOOKUP_DATA;
    const parsed = JSON.parse(raw);
    // Reject plaintext legacy overrides; AES-GCM encrypted entries load via loadEncryptedLookups()
    if (!parsed || parsed.alg === 'AES-256-GCM') {
      return DEFAULT_LOOKUP_DATA;
    }
    // Migrate legacy plaintext automatically if vault is unlocked and purge plaintext
    const merged = mergeWithDefaultLookups(parsed);
    if (isSessionVaultUnlocked()) {
      saveLookupsToStorage(merged);
    } else {
      localStorage.removeItem(LOOKUP_STORAGE_KEY_V2);
      localStorage.removeItem(LOOKUP_STORAGE_KEY_LEGACY);
    }
    return merged;
  } catch {
    return DEFAULT_LOOKUP_DATA;
  }
}

export async function loadEncryptedLookups() {
  if (typeof window === 'undefined' || !isSessionVaultUnlocked()) return DEFAULT_LOOKUP_DATA;
  try {
    const decrypted = await getEncryptedStorageItem(LOOKUP_STORAGE_KEY_V2);
    if (decrypted && typeof decrypted === 'object') {
      return mergeWithDefaultLookups(decrypted);
    }
  } catch {
    // fallback
  }
  return DEFAULT_LOOKUP_DATA;
}

export function saveLookupsToStorage(lookupData) {
  if (typeof window === 'undefined' || !isSessionVaultUnlocked()) return false;
  try {
    localStorage.removeItem(LOOKUP_STORAGE_KEY_LEGACY);
    setEncryptedStorageItem(LOOKUP_STORAGE_KEY_V2, lookupData);
    return true;
  } catch (err) {
    console.error('Failed to encrypt and save lookups to storage:', err);
    return false;
  }
}

export function parseUploadedLookupSpreadsheet(workbook, activeTabKey = 'caste') {
  if (!workbook || !workbook.SheetNames || workbook.SheetNames.length === 0) {
    throw new Error('Workbook is empty or contains no valid sheets.');
  }

  const pairsDef = [
    { key: 'category', nameKeys: ['categoryname', 'category', 'community'], idKeys: ['categoryid', 'catid'] },
    { key: 'caste', nameKeys: ['caste', 'subcaste', 'castename'], idKeys: ['casteid'] },
    { key: 'religion', nameKeys: ['religion', 'religionname'], idKeys: ['religionid', 'relid'] },
    { key: 'country', nameKeys: ['countryname', 'country', 'nationality'], idKeys: ['countryid'] },
    { key: 'state', nameKeys: ['corrstatename', 'statename', 'state', 'corrstate'], idKeys: ['corrstateid', 'stateid'] },
    { key: 'qualification', nameKeys: ['qualificationname', 'qualification', 'board', 'exam', 'qualifyingexam'], idKeys: ['qualificationfacultyid', 'facultyid', 'qualid'] },
    { key: 'stream', nameKeys: ['stream', 'streamname', 'specialization', 'branch'], idKeys: ['qualificationspecializationid', 'streamid', 'stream_id'] }
  ];

  const imported = {
    program: [],
    college: [],
    category: [],
    caste: [],
    religion: [],
    country: [],
    state: [],
    qualification: [],
    stream: []
  };

  let matchedSpecificPairs = 0;

  // Scan sheets
  for (const sheetName of workbook.SheetNames) {
    if (normalizeLookupKey(sheetName) === 'instructionsguide') continue;
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;
    const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    if (!aoa || aoa.length < 2) continue;

    // Search for header row in first 5 rows
    for (let rIdx = 0; rIdx < Math.min(5, aoa.length); rIdx++) {
      const row = aoa[rIdx];
      if (!Array.isArray(row)) continue;
      const colMap = {};
      row.forEach((cell, idx) => {
        const norm = normalizeLookupKey(cell);
        if (norm) colMap[norm] = idx;
      });

      // Check Program columns
      const progRefCol = [
        'programmenamereference',
        'pgmname',
        'programreference',
        'programmereference',
        'admissionportalprogrammename',
        'admissionportalprogramname'
      ].map(k => colMap[k]).find(idx => idx !== undefined);
      const progAdmissionYearCol = ['admissionyear', 'yearofadmission', 'admnyear'].map(k => colMap[k]).find(idx => idx !== undefined);
      const progCodeCol = ['programcode', 'progcode', 'coursecode'].map(k => colMap[k]).find(idx => idx !== undefined);
      const progWfCol = ['workflowid', 'workflow'].map(k => colMap[k]).find(idx => idx !== undefined);
      const progPortalCol = [
        'portalprogramname',
        'ourportalprogrammename',
        'ourportalprogramname',
        'portalprogrammename'
      ].map(k => colMap[k]).find(idx => idx !== undefined);
      const progNameCol = ['programname', 'fullname', 'name', 'programmetermname', 'programtermname'].map(k => colMap[k]).find(idx => idx !== undefined && idx !== progRefCol && idx !== progPortalCol);
      const progYearCol = ['programmeyear', 'programyear', 'academicyear'].map(k => colMap[k]).find(idx => idx !== undefined);
      const progTermLabelCol = ['programmeterm', 'programterm', 'term'].map(k => colMap[k]).find(idx => idx !== undefined);
      const termCols = [];
      for (let tIdx = 1; tIdx <= MAX_PROGRAM_TERMS; tIdx++) {
        const tc = [
          `programmetermname${tIdx}`,
          `programmeterm${tIdx}`,
          `programterm${tIdx}`,
          `term${tIdx}`
        ].map(k => colMap[k]).find(idx => idx !== undefined);
        const yc = [`programmeyear${tIdx}`, `programyear${tIdx}`, `year${tIdx}`].map(k => colMap[k]).find(idx => idx !== undefined);
        const lc = [`programmetermlabel${tIdx}`, `termlabel${tIdx}`].map(k => colMap[k]).find(idx => idx !== undefined);
        if (tc !== undefined) termCols.push({ tc, yc, lc });
      }

      if ((progRefCol !== undefined || progNameCol !== undefined || progPortalCol !== undefined) && (progCodeCol !== undefined || progWfCol !== undefined)) {
        matchedSpecificPairs++;
        const byIdentity = new Map(imported.program.map(x => [getProgramIdentityKey(x), x]));
        for (let r = rIdx + 1; r < aoa.length; r++) {
          const dataRow = aoa[r];
          if (!Array.isArray(dataRow)) continue;
          const pgmName = String(progRefCol !== undefined ? dataRow[progRefCol] : (progPortalCol !== undefined ? dataRow[progPortalCol] : (dataRow[progNameCol] || ''))).trim();
          const admissionYear = String(progAdmissionYearCol !== undefined ? dataRow[progAdmissionYearCol] : '').trim();
          const code = String(progCodeCol !== undefined ? dataRow[progCodeCol] : '').trim();
          const workflowId = String(progWfCol !== undefined ? dataRow[progWfCol] : '').trim();
          const portalProgramName = String(progPortalCol !== undefined ? dataRow[progPortalCol] : '').trim();
          const primaryName = String(progNameCol !== undefined ? dataRow[progNameCol] : '').trim();
          const primaryYear = String(progYearCol !== undefined ? dataRow[progYearCol] : '').trim();
          const primaryTermLabel = String(progTermLabelCol !== undefined ? dataRow[progTermLabelCol] : '').trim();
          const rowTermDetails = [];
          if (primaryName) {
            rowTermDetails.push({ year: primaryYear, term: primaryTermLabel, name: primaryName });
          }
          for (const { tc, yc, lc } of termCols) {
            const tv = String(dataRow[tc] || '').trim();
            if (!tv) continue;
            const yv = String(yc !== undefined ? dataRow[yc] : '').trim();
            const lv = String(lc !== undefined ? dataRow[lc] : '').trim();
            rowTermDetails.push({ year: yv, term: lv, name: tv });
          }
          if (rowTermDetails.length === 0 && (portalProgramName || pgmName)) {
            rowTermDetails.push({ year: primaryYear, term: primaryTermLabel, name: portalProgramName || pgmName });
          }
          if (!pgmName) continue;

          const candidate = normalizeProgramEntry({
            pgmName,
            admissionYear,
            code,
            workflowId,
            portalProgramName,
            termDetails: rowTermDetails,
            name: rowTermDetails[0]?.name || pgmName
          });
          const idKey = getProgramIdentityKey(candidate);
          const existing = byIdentity.get(idKey);
          if (existing) {
            const merged = normalizeProgramEntry({
              ...existing,
              admissionYear: existing.admissionYear || candidate.admissionYear,
              portalProgramName: existing.portalProgramName || candidate.portalProgramName,
              termDetails: [...(existing.termDetails || []), ...candidate.termDetails]
            });
            Object.assign(existing, merged);
          } else {
            byIdentity.set(idKey, candidate);
            imported.program.push(candidate);
          }
        }
      }

      // Check College columns (ignore User Details / College Email Directory sheets that share College Code/Name without CollegeId)
      const clgIdCol = ['collegeid', 'colid'].map(k => colMap[k]).find(idx => idx !== undefined);
      const clgCodeCol = ['collegecode', 'colcode', 'centrecode'].map(k => colMap[k]).find(idx => idx !== undefined);
      const clgNameCol = ['collegename', 'college', 'centername'].map(k => colMap[k]).find(idx => idx !== undefined);
      const clgRefCol = ['clgname', 'collegeref', 'collegeaddress', 'campus'].map(k => colMap[k]).find(idx => idx !== undefined);
      const isEmailOrUserRosterSheet =
        clgIdCol === undefined &&
        (colMap.emailid !== undefined || colMap.email !== undefined || colMap.officialemailid !== undefined || colMap.facultyindex !== undefined || colMap.mobile !== undefined);

      if ((clgIdCol !== undefined || (clgCodeCol !== undefined && !isEmailOrUserRosterSheet)) && (clgNameCol !== undefined || clgRefCol !== undefined)) {
        matchedSpecificPairs++;
        const seen = new Set(imported.college.map(x => (x.name + '_' + x.id).toLowerCase()));
        for (let r = rIdx + 1; r < aoa.length; r++) {
          const dataRow = aoa[r];
          if (!Array.isArray(dataRow)) continue;
          const id = String(clgIdCol !== undefined ? dataRow[clgIdCol] : (clgCodeCol !== undefined ? dataRow[clgCodeCol] : '')).trim();
          const code = String(clgCodeCol !== undefined ? dataRow[clgCodeCol] : id).trim();
          const name = String(clgNameCol !== undefined ? dataRow[clgNameCol] : (clgRefCol !== undefined ? dataRow[clgRefCol] : '')).trim();
          const clgRef = String(clgRefCol !== undefined ? dataRow[clgRefCol] : name).trim();
          const dedupeKey = (name + '_' + id).toLowerCase();
          if (name && !seen.has(dedupeKey)) {
            seen.add(dedupeKey);
            imported.college.push({ id, code, name, clgRef });
          }
        }
      }

      // Check standard 2-column pairs
      for (const pair of pairsDef) {
        const nameCol = pair.nameKeys.map(k => colMap[k]).find(idx => idx !== undefined);
        const idCol = pair.idKeys.map(k => colMap[k]).find(idx => idx !== undefined);

        if (nameCol !== undefined && idCol !== undefined) {
          matchedSpecificPairs++;
          const seen = new Set(imported[pair.key].map(x => x.name.toLowerCase()));
          for (let r = rIdx + 1; r < aoa.length; r++) {
            const dataRow = aoa[r];
            if (!Array.isArray(dataRow)) continue;
            const name = String(dataRow[nameCol] || '').trim();
            const id = String(dataRow[idCol] !== undefined && dataRow[idCol] !== null ? dataRow[idCol] : '').trim();
            if (name && id && !seen.has(name.toLowerCase())) {
              seen.add(name.toLowerCase());
              imported[pair.key].push({ name, id });
            }
          }
        }
      }
    }
  }

  // Fallback: If no specific pairs matched but sheet has 2 columns, map to activeTabKey (if not program/college)
  if (matchedSpecificPairs === 0) {
    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
    const aoa = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: '' });
    if (aoa && aoa.length >= 2) {
      const headerRow = aoa[0];
      let nameIdx = 0;
      let idIdx = 1;

      // Detect if second column looks like ID
      const h0 = String(headerRow[0] || '').toLowerCase();
      const h1 = String(headerRow[1] || '').toLowerCase();
      if (h0.includes('id') && !h1.includes('id')) {
        idIdx = 0;
        nameIdx = 1;
      }

      const targetKey = (activeTabKey && imported[activeTabKey] && activeTabKey !== 'program' && activeTabKey !== 'college') ? activeTabKey : 'caste';
      const seen = new Set();
      for (let r = 1; r < aoa.length; r++) {
        const dataRow = aoa[r];
        if (!Array.isArray(dataRow)) continue;
        const name = String(dataRow[nameIdx] || '').trim();
        const id = String(dataRow[idIdx] !== undefined && dataRow[idIdx] !== null ? dataRow[idIdx] : '').trim();
        if (name && id && !seen.has(name.toLowerCase())) {
          seen.add(name.toLowerCase());
          imported[targetKey].push({ name, id });
        }
      }
    }
  }

  const summary = {};
  let total = 0;
  for (const k of Object.keys(imported)) {
    summary[k] = imported[k].length;
    total += imported[k].length;
  }

  return { imported, summary, total };
}
