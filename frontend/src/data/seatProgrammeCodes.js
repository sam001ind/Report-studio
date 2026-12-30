/**
 * Default programme list for the Seat Number Generator.
 * One programme per line, tab-separated: exact programme name, seat number code, Term ID.
 * Two names may share a code on purpose (both B.Com Computer Application batches use CCA).
 */
const RAW_PROGRAMME_CODES = `
Bachelor of Social Work(with Credits)-Regular-FYUGP-2025-BSW	BSW	273
Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-Business Administration	BBA	259
Bachelor of Science in Psychology(with Credits)-Regular-FYUGP-2025-Psychology	PSY	292
Bachelor of Arts in Afzal-Ul-Ulama(with Credits)-Regular-FYUGP-2025-Afzal-Ul-Ulama	AFZ	268
Bachelor of Computer Application(with Credits)-Regular-FYUGP-2025-Computer Application	BCA	290
Bachelor of Commerce(Computer Application)(with Credits)-Regular-FYUGP-2025-Commerce	CCA	261
Bachelor of Commerce(Logistics)(with Credits)-Regular-FYUGP-2025-Commerce	CLO	261
Bachelor of Commerce(Co-operation)(with Credits)-Regular-FYUGP-2025-Commerce	CCO	261
Bachelor of Arts in English(with Credits)-Regular-FYUGP-2025-English	ENG	255
Bachelor of Arts in History(with Credits)-Regular-FYUGP-2025-History	HIS	257
Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA-TTM	BTM	280
Bachelor of  Science in Physics(with Credits)-Regular-FYUGP-2025-Physics	PHY	271
Bachelor of Science in Zoology(with Credits)-Regular-FYUGP-2025-Zoology	ZOO	305
Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2025-Functional English	FNG	250
Bachelor of Science in Computer Science (with Credits)-Regular-FYUGP-2025-Computer Science	CSC	253
Bachelor of Arts in Social Science-Economics(with Credits)-Regular-FYUGP-2025-Social Science-Economics	SSE	288
Bachelor of Commerce(Data Analytics )(with Credits)-Regular-FYUGP-2025-Commerce	CDA	261
Bachelor of Science in Microbiology(with Credits)-Regular-FYUGP-2025-Microbiology	MBG	300
Bachelor of Science in Food Technology(with Credits)-Regular-FYUGP-2025-Food Technology	FTY	306
Bachelor of Science in Nutrition and Dietetics(with Credits)-Regular-FYUGP-2026-Nutrition and Dietetics	BND	673
Bachelor of Science in Biotechnology(with Credits)-Regular-FYUGP-2025-Biotechnology	BTC	302
Bachelor of Commerce(Finance)(with Credits)-Regular-FYUGP-2025-Commerce	CFI	261
Bachelor of Arts in Malayalam(with Credits)-Regular-FYUGP-2025-Malayalam	MAL	247
Bachelor of  Science  in Chemistry(with Credits)-Regular-FYUGP-2025-Chemistry	CHE	267
Bachelor of Computer Application Data Science(with Credits)-Regular-FYUGP-2026-Computer Application	BDS	290
Bachelor of Travel and Tourism Management(with Credits)-Regular-FYUGP-2025-Travel and Tourism Management	TTM	277
Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Hospital Administration	BBH	269
Bachelor of Science in Biochemistry(with Credits)-Regular-FYUGP-2025-Biochemistry	BCH	307
Bachelor of Science in Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Artificial Intelligence and Machine Learning	AML	258
Bachelor of Commerce(Marketing)(with Credits)-Regular-FYUGP-2025-Commerce	CMA	261
Bachelor of  Arts in Carnatic Music(with Credits)-Regular-FYUGP-2025-Carnatic Music	MUS	282
Bachelor of  Arts in Bharatanatyam(with Credits)-Regular-FYUGP-2025-Bharatanatyam	BHA	265
Bachelor of Science in Forestry(with Credits)-Regular-FYUGP-2025-Forestry	FOR	294
Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2025-Botany	BOT	299
Bachelor of Arts in Economics(with Credits)-Regular-FYUGP-2025-Economics	ECO	283
Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada	KAN	244
Bachelor of Science in Statistics(with Credits)-Regular-FYUGP-2025-Statistics	STA	246
Bachelor of Business Administration - Logistics(with Credits)-Regular-FYUGP-2025-Business Administration	BBL	259
Bachelor of Commerce(Finance with Forensic Accounting)(with Credits)-Regular-FYUGP-2025-Commerce	CFF	261
Bachelor of Science in Geoinformatics and Remote Sensing(with Credits)-Regular-FYUGP-2025-Geoinformatics and Remote Sensing	GRS	308
Bachelor of Science in Psychology and Neurosciences(with Credits)-Regular-FYUGP-2025-Psychology and Neurosciences	PNS	297
Bachelor of Science in Interior Designing & Furnishing(with Credits)-Regular-FYUGP-2025-Interior Designing & Furnishing	IDF	295
Bachelor of Science in Costume and Fashion Designing(with Credits)-Regular-FYUGP-2025-Costume and Fashion Designing	CFD	309
Bachelor of Science in Electronics(with Credits)-Regular-FYUGP-2025-Electronics	ELE	293
Bachelor of Arts in Arabic(with Credits)-Regular-FYUGP-2025-Arabic	ARB	254
Bachelor of Business Administration (with Credits)-Regular-FYUGP-2025-BBA Aviation & Hospitality	BAH	275
Bachelor of Science in Geology(with Credits)-Regular-FYUGP-2025-Geology	GEL	304
Bachelor of Science in Data Analytics(with Credits)-Regular-FYUGP-2025-Computer Science	BDA	253
Bachelor of Science in Hotel Management and Catering Science(with Credits)-Regular-FYUGP-2025-Hotel Management and Catering Science	HMC	310
Bachelor of Arts in Functional Hindi(with Credits)-Regular-FYUGP-2025-Functional Hindi	FHI	249
Bachelor of Arts in Hindi(with Credits)-Regular-FYUGP-2025-Hindi	HIN	248
Bachelor of Science in Mathematics(with Credits)-Regular-FYUGP-2025-Mathematics	MAT	256
Bachelor of Arts in Political Science(with Credits)-Regular-FYUGP-2025-Political Science	POL	251
Bachelor of Science in Computer Science with Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Computer Science with Artificial Intelligence and Machine Learning	CSA	260
Bachelor of Commerce (Business Analytics)(with Credits)-Regular-FYUGP-2026-Commerce	CBA	261
Bachelor of Computer Application Artificial Intelligence(with Credits)-Regular-FYUGP-2025-Computer Application	BAI	290
Bachelor of Science in Geography(with Credits)-Regular-FYUGP-2025-Geography	GEO	319
Bachelor of Science in Cyber Security(with Credits)-Regular-FYUGP-2025-Computer Science	CSY	253
Bachelor of Science in Polymer Chemistry(with Credits)-Regular-FYUGP-2025-Polymer Chemistry	PCH	301
Bachelor of Science in Plant Science(with Credits)-Regular-FYUGP-2025-Plant Science	PLS	298
Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation and Airport Management	BAM	263
Bachelor of  Journalism with Multimedia and Communication (with Credits)-Regular-FYUGP-2025-BJMC	JMC	279
Bachelor of Arts in Development Economics(with Credits)-Regular-FYUGP-2025-Development Economics	DEC	286
Bachelor of Commerce(Computer Application) - Special Batch(with Credits)-Regular-FYUGP-2025-Commerce	CCA	261
Bachelor of Arts in Arabic and Islamic History(with Credits)-Regular-FYUGP-2025-Arabic and Islamic History	AIH	291
Bachelor of Science in Life Sciences (Zoology ) & Computational Biology(with Credits)-Regular-FYUGP-2025-Life Sciences(Zoology) & Computational Biology	ZCB	289
Bachelor of Arts in Social Science - History(with Credits)-Regular-FYUGP-2025-Social Science - History	SSH	287
Bachelor of Arts in Philosophy(with Credits)-Regular-FYUGP-2025-Philosophy	PHL	262
Bachelor of Science in Computational Mathematics(with Credits)-Regular-FYUGP-2025-Computational Mathematics	CMT	252
Bachelor of Arts in Sanskrit(with Credits)-Regular-FYUGP-2025-Sanskrit	SAN	274
Bachelor of Arts in Urdu and Islamic History(with Credits)-Regular-FYUGP-2025-Urdu and Islamic History	UIH	285
Bachelor of Science Data Science & Logistics(with Credits)-Regular-FYUGP-2026-Data Science & Logistics	DSL	672
Bachelor of Science in Mathematics for Machine Learning and Data Science(with Credits)-Regular-FYUGP-2026-Mathematics	MMD	256
Bachelor of Science in Data Science(with Credits)-Regular-FYUGP-2026-Data Science	DAS	671
`;

/** Collapse repeated spaces and ignore case, so small typing differences still match. */
export const normalizeProgrammeName = (name) =>
  String(name ?? '').replace(/\s+/g, ' ').trim().toLowerCase();

/**
 * Reads tab-separated lines (as pasted from Excel): programme name, then the
 * code, the Term ID, or both. A value of digits only is a Term ID.
 * Returns the good rows and the lines it could not read.
 */
export const parseProgrammeCodeText = (text) => {
  const entries = [];
  const rejected = [];
  for (const line of String(text || '').split(/\r?\n/)) {
    if (!line.trim()) continue;
    const [name, ...values] = line.split('\t').map((v) => v.trim());
    const filled = values.filter(Boolean).map((v) => v.toUpperCase());
    const termIds = filled.filter((v) => /^\d+$/.test(v));
    const codes = filled.filter((v) => /^(?=.*[A-Z])[A-Z0-9]+$/.test(v));
    if (name && filled.length > 0 && termIds.length <= 1 && codes.length <= 1 && termIds.length + codes.length === filled.length) {
      const entry = { name };
      if (codes.length > 0) entry.code = codes[0];
      if (termIds.length > 0) entry.termId = termIds[0];
      entries.push(entry);
    } else {
      rejected.push(line.trim());
    }
  }
  return { entries, rejected };
};

export const DEFAULT_PROGRAMME_CODES = parseProgrammeCodeText(RAW_PROGRAMME_CODES).entries;

const STORAGE_KEY = 'rs_seat_programme_codes_v1';

export const loadProgrammeCodes = () => {
  try {
    const saved = JSON.parse(window.localStorage.getItem(STORAGE_KEY) || 'null');
    if (Array.isArray(saved)) {
      const clean = saved.filter((e) => e && typeof e.name === 'string' && typeof e.code === 'string');
      // Lists saved before Term IDs existed take them from the built-in list
      const builtIn = new Map(DEFAULT_PROGRAMME_CODES.map((e) => [normalizeProgrammeName(e.name), e.termId]));
      if (clean.length > 0) {
        return clean.map((e) => ({ ...e, termId: String(e.termId ?? builtIn.get(normalizeProgrammeName(e.name)) ?? '') }));
      }
    }
  } catch {
    // Unreadable or blocked storage: use the built-in list
  }
  return DEFAULT_PROGRAMME_CODES;
};

/** Returns false when the browser would not store the list. */
export const saveProgrammeCodes = (entries) => {
  try {
    if (entries === DEFAULT_PROGRAMME_CODES) window.localStorage.removeItem(STORAGE_KEY);
    else window.localStorage.setItem(STORAGE_KEY, JSON.stringify(entries));
    return true;
  } catch {
    return false;
  }
};

/** Adds or updates entries by normalised programme name; a value that is not given keeps its old one. */
export const mergeProgrammeCodes = (current, additions) => {
  const byName = new Map(current.map((e) => [normalizeProgrammeName(e.name), e]));
  additions.forEach((e) => {
    const key = normalizeProgrammeName(e.name);
    byName.set(key, { code: '', termId: '', ...byName.get(key), ...e });
  });
  return [...byName.values()];
};
