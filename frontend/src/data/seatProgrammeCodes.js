/**
 * Default programme name -> seat number code list for the Seat Number Generator.
 * One programme per line: exact programme name, a tab, the code.
 * Two names may share a code on purpose (both B.Com Computer Application batches use CCA).
 */
const RAW_PROGRAMME_CODES = `
Bachelor of Social Work(with Credits)-Regular-FYUGP-2025-BSW	BSW
Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-Business Administration	BBA
Bachelor of Science in Psychology(with Credits)-Regular-FYUGP-2025-Psychology	PSY
Bachelor of Arts in Afzal-Ul-Ulama(with Credits)-Regular-FYUGP-2025-Afzal-Ul-Ulama	AFZ
Bachelor of Computer Application(with Credits)-Regular-FYUGP-2025-Computer Application	BCA
Bachelor of Commerce(Computer Application)(with Credits)-Regular-FYUGP-2025-Commerce	CCA
Bachelor of Commerce(Logistics)(with Credits)-Regular-FYUGP-2025-Commerce	CLO
Bachelor of Commerce(Co-operation)(with Credits)-Regular-FYUGP-2025-Commerce	CCO
Bachelor of Arts in English(with Credits)-Regular-FYUGP-2025-English	ENG
Bachelor of Arts in History(with Credits)-Regular-FYUGP-2025-History	HIS
Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA-TTM	BTM
Bachelor of  Science in Physics(with Credits)-Regular-FYUGP-2025-Physics	PHY
Bachelor of Science in Zoology(with Credits)-Regular-FYUGP-2025-Zoology	ZOO
Bachelor of Arts in Functional English(with Credits)-Regular-FYUGP-2025-Functional English	FNG
Bachelor of Science in Computer Science (with Credits)-Regular-FYUGP-2025-Computer Science	CSC
Bachelor of Arts in Social Science-Economics(with Credits)-Regular-FYUGP-2025-Social Science-Economics	SSE
Bachelor of Commerce(Data Analytics )(with Credits)-Regular-FYUGP-2025-Commerce	CDA
Bachelor of Science in Microbiology(with Credits)-Regular-FYUGP-2025-Microbiology	MBG
Bachelor of Science in Food Technology(with Credits)-Regular-FYUGP-2025-Food Technology	FTY
Bachelor of Science in Nutrition and Dietetics(with Credits)-Regular-FYUGP-2026-Nutrition and Dietetics	BND
Bachelor of Science in Biotechnology(with Credits)-Regular-FYUGP-2025-Biotechnology	BTC
Bachelor of Commerce(Finance)(with Credits)-Regular-FYUGP-2025-Commerce	CFI
Bachelor of Arts in Malayalam(with Credits)-Regular-FYUGP-2025-Malayalam	MAL
Bachelor of  Science  in Chemistry(with Credits)-Regular-FYUGP-2025-Chemistry	CHE
Bachelor of Computer Application Data Science(with Credits)-Regular-FYUGP-2026-Computer Application	BDS
Bachelor of Travel and Tourism Management(with Credits)-Regular-FYUGP-2025-Travel and Tourism Management	TTM
Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Hospital Administration	BBH
Bachelor of Science in Biochemistry(with Credits)-Regular-FYUGP-2025-Biochemistry	BCH
Bachelor of Science in Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Artificial Intelligence and Machine Learning	AML
Bachelor of Commerce(Marketing)(with Credits)-Regular-FYUGP-2025-Commerce	CMA
Bachelor of  Arts in Carnatic Music(with Credits)-Regular-FYUGP-2025-Carnatic Music	MUS
Bachelor of  Arts in Bharatanatyam(with Credits)-Regular-FYUGP-2025-Bharatanatyam	BHA
Bachelor of Science in Forestry(with Credits)-Regular-FYUGP-2025-Forestry	FOR
Bachelor of Science in Botany(with Credits)-Regular-FYUGP-2025-Botany	BOT
Bachelor of Arts in Economics(with Credits)-Regular-FYUGP-2025-Economics	ECO
Bachelor of Arts in Kannada(with Credits)-Regular-FYUGP-2025-Kannada	KAN
Bachelor of Science in Statistics(with Credits)-Regular-FYUGP-2025-Statistics	STA
Bachelor of Business Administration - Logistics(with Credits)-Regular-FYUGP-2025-Business Administration	BBL
Bachelor of Commerce(Finance with Forensic Accounting)(with Credits)-Regular-FYUGP-2025-Commerce	CFF
Bachelor of Science in Geoinformatics and Remote Sensing(with Credits)-Regular-FYUGP-2025-Geoinformatics and Remote Sensing	GRS
Bachelor of Science in Psychology and Neurosciences(with Credits)-Regular-FYUGP-2025-Psychology and Neurosciences	PNS
Bachelor of Science in Interior Designing & Furnishing(with Credits)-Regular-FYUGP-2025-Interior Designing & Furnishing	IDF
Bachelor of Science in Costume and Fashion Designing(with Credits)-Regular-FYUGP-2025-Costume and Fashion Designing	CFD
Bachelor of Science in Electronics(with Credits)-Regular-FYUGP-2025-Electronics	ELE
Bachelor of Arts in Arabic(with Credits)-Regular-FYUGP-2025-Arabic	ARB
Bachelor of Business Administration (with Credits)-Regular-FYUGP-2025-BBA Aviation & Hospitality	BAH
Bachelor of Science in Geology(with Credits)-Regular-FYUGP-2025-Geology	GEL
Bachelor of Science in Data Analytics(with Credits)-Regular-FYUGP-2025-Computer Science	BDA
Bachelor of Science in Hotel Management and Catering Science(with Credits)-Regular-FYUGP-2025-Hotel Management and Catering Science	HMC
Bachelor of Arts in Functional Hindi(with Credits)-Regular-FYUGP-2025-Functional Hindi	FHI
Bachelor of Arts in Hindi(with Credits)-Regular-FYUGP-2025-Hindi	HIN
Bachelor of Science in Mathematics(with Credits)-Regular-FYUGP-2025-Mathematics	MAT
Bachelor of Arts in Political Science(with Credits)-Regular-FYUGP-2025-Political Science	POL
Bachelor of Science in Computer Science with Artificial Intelligence and Machine Learning(with Credits)-Regular-FYUGP-2025-Computer Science with Artificial Intelligence and Machine Learning	CSA
Bachelor of Commerce (Business Analytics)(with Credits)-Regular-FYUGP-2026-Commerce	CBA
Bachelor of Computer Application Artificial Intelligence(with Credits)-Regular-FYUGP-2025-Computer Application	BAI
Bachelor of Science in Geography(with Credits)-Regular-FYUGP-2025-Geography	GEO
Bachelor of Science in Cyber Security(with Credits)-Regular-FYUGP-2025-Computer Science	CSY
Bachelor of Science in Polymer Chemistry(with Credits)-Regular-FYUGP-2025-Polymer Chemistry	PCH
Bachelor of Science in Plant Science(with Credits)-Regular-FYUGP-2025-Plant Science	PLS
Bachelor of Business Administration(with Credits)-Regular-FYUGP-2025-BBA Aviation and Airport Management	BAM
Bachelor of  Journalism with Multimedia and Communication (with Credits)-Regular-FYUGP-2025-BJMC	JMC
Bachelor of Arts in Development Economics(with Credits)-Regular-FYUGP-2025-Development Economics	DEC
Bachelor of Commerce(Computer Application) - Special Batch(with Credits)-Regular-FYUGP-2025-Commerce	CCA
Bachelor of Arts in Arabic and Islamic History(with Credits)-Regular-FYUGP-2025-Arabic and Islamic History	AIH
Bachelor of Science in Life Sciences (Zoology ) & Computational Biology(with Credits)-Regular-FYUGP-2025-Life Sciences(Zoology) & Computational Biology	ZCB
Bachelor of Arts in Social Science - History(with Credits)-Regular-FYUGP-2025-Social Science - History	SSH
Bachelor of Arts in Philosophy(with Credits)-Regular-FYUGP-2025-Philosophy	PHL
Bachelor of Science in Computational Mathematics(with Credits)-Regular-FYUGP-2025-Computational Mathematics	CMT
Bachelor of Arts in Sanskrit(with Credits)-Regular-FYUGP-2025-Sanskrit	SAN
Bachelor of Arts in Urdu and Islamic History(with Credits)-Regular-FYUGP-2025-Urdu and Islamic History	UIH
Bachelor of Science Data Science & Logistics(with Credits)-Regular-FYUGP-2026-Data Science & Logistics	DSL
Bachelor of Science in Mathematics for Machine Learning and Data Science(with Credits)-Regular-FYUGP-2026-Mathematics	MMD
Bachelor of Science in Data Science(with Credits)-Regular-FYUGP-2026-Data Science	DAS
`;

/** Collapse repeated spaces and ignore case, so small typing differences still match. */
export const normalizeProgrammeName = (name) =>
  String(name ?? '').replace(/\s+/g, ' ').trim().toLowerCase();

/** Reads "name<TAB>code" lines (as pasted from Excel). Returns the good rows and the lines it could not read. */
export const parseProgrammeCodeText = (text) => {
  const entries = [];
  const rejected = [];
  for (const line of String(text || '').split(/\r?\n/)) {
    if (!line.trim()) continue;
    const cut = line.lastIndexOf('\t');
    const name = cut > 0 ? line.slice(0, cut).trim() : '';
    const code = cut > 0 ? line.slice(cut + 1).trim().toUpperCase() : '';
    if (name && /^[A-Z0-9]+$/.test(code)) entries.push({ name, code });
    else rejected.push(line.trim());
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
      if (clean.length > 0) return clean;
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

/** Adds or replaces entries, matching on the normalised programme name. */
export const mergeProgrammeCodes = (current, additions) => {
  const byName = new Map(current.map((e) => [normalizeProgrammeName(e.name), e]));
  additions.forEach((e) => byName.set(normalizeProgrammeName(e.name), e));
  return [...byName.values()];
};
