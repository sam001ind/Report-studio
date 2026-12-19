import {
  getEncryptedStorageItem,
  setEncryptedStorageItem,
  isSessionVaultUnlocked
} from './securityCrypto.js';
import {
  normalizeStudentCourseEntry,
  toCompactCourseTuple,
  fromCompactCourseTuple,
  mergeStudentCourseEntries
} from './studentCourseHelpers.js';

export const STUDENT_COURSE_STORAGE_KEY = 'opsgrid_student_course_selections_v1';
const STUDENT_COURSE_CONFIG_MANIFEST = 'opsgrid_student_course_selections_v1_manifest';
const STUDENT_COURSE_CONFIG_CHUNK_PREFIX = 'opsgrid_student_course_selections_v1_chunk_';
const CONFIG_CHUNK_SIZE = 3500;
const DB_BATCH_SIZE = 500;
const LOCAL_CACHE_MAX_ROWS = 6000;

export const loadEncryptedStudentCourses = async () => {
  if (!isSessionVaultUnlocked()) return [];
  try {
    const data = await getEncryptedStorageItem(STUDENT_COURSE_STORAGE_KEY);
    if (!Array.isArray(data)) return [];
    return data.map((row) => (Array.isArray(row) ? fromCompactCourseTuple(row) : normalizeStudentCourseEntry(row)));
  } catch {
    return [];
  }
};

export const saveEncryptedStudentCourses = async (entries = []) => {
  if (!isSessionVaultUnlocked()) return false;
  try {
    // Guard localStorage quota on massive multi-term datasets while preserving primary Supabase store
    if (!Array.isArray(entries) || entries.length > LOCAL_CACHE_MAX_ROWS) {
      return false;
    }
    const compact = entries.map(toCompactCourseTuple);
    return await setEncryptedStorageItem(STUDENT_COURSE_STORAGE_KEY, compact);
  } catch {
    return false;
  }
};

const rowToDbPayload = (entry, uploadedBy = '') => {
  const e = normalizeStudentCourseEntry(entry);
  return {
    entry_signature: e.entrySignature,
    prn: e.prn,
    seat_number: e.seatNumber,
    faculty: e.faculty,
    program_term_name: e.programTermName,
    bundle_number: e.bundleNumber,
    course_code: e.courseCode,
    course_name: e.courseName,
    section: e.section,
    marks: e.marks,
    remark: e.remark,
    am_max_marks: e.amMaxMarks,
    at_max_marks: e.atMaxMarks,
    teaching_learning_method: e.teachingLearningMethod,
    assessment_type: e.assessmentType,
    assessment_method: e.assessmentMethod,
    user_name: e.userName,
    imported_on: e.importedOn,
    user_type: e.userType,
    import_type: e.importType,
    adec_name: e.adecName,
    source_file: e.sourceFile,
    uploaded_by: uploadedBy
  };
};

const dbRowToEntry = (row = {}) =>
  normalizeStudentCourseEntry({
    entrySignature: row.entry_signature,
    prn: row.prn,
    seatNumber: row.seat_number,
    faculty: row.faculty,
    programTermName: row.program_term_name,
    bundleNumber: row.bundle_number,
    courseCode: row.course_code,
    courseName: row.course_name,
    section: row.section,
    marks: row.marks,
    remark: row.remark,
    amMaxMarks: row.am_max_marks,
    atMaxMarks: row.at_max_marks,
    teachingLearningMethod: row.teaching_learning_method,
    assessmentType: row.assessment_type,
    assessmentMethod: row.assessment_method,
    userName: row.user_name,
    importedOn: row.imported_on,
    userType: row.user_type,
    importType: row.import_type,
    adecName: row.adec_name,
    sourceFile: row.source_file
  });

export const fetchStudentCoursesFromSupabase = async (supabaseClient, userId = null) => {
  if (!supabaseClient) {
    const cached = await loadEncryptedStudentCourses();
    return { entries: cached, source: cached.length > 0 ? 'encrypted_cache' : 'offline' };
  }

  try {
    const { data: sessionData } = await supabaseClient.auth.getSession();
    const activeUserId = userId || sessionData?.session?.user?.id || null;
    if (!activeUserId) {
      return { entries: [], source: 'unauthenticated' };
    }

    // 1. Try dedicated indexed table public.student_course_selections
    const pageSize = 1000;
    let from = 0;
    let collected = [];
    let tableAvailable = true;

    while (true) {
      const { data, error } = await supabaseClient
        .from('student_course_selections')
        .select('*')
        .order('id', { ascending: true })
        .range(from, from + pageSize - 1);

      if (error) {
        tableAvailable = false;
        break;
      }
      if (!data || data.length === 0) break;
      collected = collected.concat(data.map(dbRowToEntry));
      if (data.length < pageSize) break;
      from += pageSize;
    }

    if (tableAvailable) {
      const merged = mergeStudentCourseEntries([], collected).entries;
      await saveEncryptedStudentCourses(merged);
      return { entries: merged, source: 'supabase_table' };
    }

    // 2. Fallback to chunked authenticated public.configs records
    const { data: cfgRows, error: cfgErr } = await supabaseClient
      .from('configs')
      .select('name, config_data')
      .eq('user_id', activeUserId)
      .like('name', `${STUDENT_COURSE_CONFIG_CHUNK_PREFIX}%`)
      .order('name', { ascending: true });

    if (!cfgErr && Array.isArray(cfgRows) && cfgRows.length > 0) {
      let decoded = [];
      for (const row of cfgRows) {
        const tuples = row?.config_data?.records;
        if (Array.isArray(tuples)) {
          decoded = decoded.concat(tuples.map(fromCompactCourseTuple));
        }
      }
      const merged = mergeStudentCourseEntries([], decoded).entries;
      await saveEncryptedStudentCourses(merged);
      return { entries: merged, source: 'supabase_configs' };
    }
  } catch (err) {
    console.warn('Student course selection fetch fallback:', err);
  }

  const cached = await loadEncryptedStudentCourses();
  return { entries: cached, source: cached.length > 0 ? 'encrypted_cache' : 'empty' };
};

export const syncStudentCoursesToSupabase = async (
  supabaseClient,
  allEntries = [],
  userId = null,
  userEmail = ''
) => {
  const cleanEntries = mergeStudentCourseEntries([], allEntries).entries;
  await saveEncryptedStudentCourses(cleanEntries);

  if (!supabaseClient) {
    return { ok: false, source: 'offline', error: 'Supabase client unavailable' };
  }

  try {
    const { data: sessionData } = await supabaseClient.auth.getSession();
    const activeUserId = userId || sessionData?.session?.user?.id || null;
    const activeEmail = userEmail || sessionData?.session?.user?.email || '';
    if (!activeUserId) {
      return { ok: false, source: 'unauthenticated', error: 'Active login required to save records.' };
    }

    // 1. Try dedicated table public.student_course_selections
    const { error: probeErr } = await supabaseClient
      .from('student_course_selections')
      .select('id')
      .limit(1);

    if (!probeErr) {
      const { error: delErr } = await supabaseClient
        .from('student_course_selections')
        .delete()
        .neq('id', 0);

      if (!delErr) {
        for (let i = 0; i < cleanEntries.length; i += DB_BATCH_SIZE) {
          const slice = cleanEntries
            .slice(i, i + DB_BATCH_SIZE)
            .map((entry) => rowToDbPayload(entry, activeEmail));
          const { error: insErr } = await supabaseClient
            .from('student_course_selections')
            .upsert(slice, { onConflict: 'entry_signature' });
          if (insErr) throw insErr;
        }
        return { ok: true, source: 'supabase_table', count: cleanEntries.length };
      }
    }

    // 2. Fallback to chunked authenticated public.configs storage
    await supabaseClient
      .from('configs')
      .delete()
      .eq('user_id', activeUserId)
      .like('name', `${STUDENT_COURSE_CONFIG_CHUNK_PREFIX}%`);

    await supabaseClient
      .from('configs')
      .delete()
      .eq('user_id', activeUserId)
      .eq('name', STUDENT_COURSE_CONFIG_MANIFEST);

    const chunkTotal = Math.ceil(cleanEntries.length / CONFIG_CHUNK_SIZE);
    for (let c = 0; c < chunkTotal; c++) {
      const slice = cleanEntries.slice(c * CONFIG_CHUNK_SIZE, (c + 1) * CONFIG_CHUNK_SIZE);
      const { error: chunkErr } = await supabaseClient.from('configs').insert([
        {
          name: `${STUDENT_COURSE_CONFIG_CHUNK_PREFIX}${String(c).padStart(4, '0')}`,
          user_id: activeUserId,
          config_data: {
            isStudentCourseChunk: true,
            chunkIndex: c,
            chunkCount: chunkTotal,
            rowCount: slice.length,
            updatedAt: new Date().toISOString(),
            records: slice.map(toCompactCourseTuple)
          }
        }
      ]);
      if (chunkErr) throw chunkErr;
    }

    if (cleanEntries.length > 0) {
      await supabaseClient.from('configs').insert([
        {
          name: STUDENT_COURSE_CONFIG_MANIFEST,
          user_id: activeUserId,
          config_data: {
            isStudentCourseManifest: true,
            chunkCount: chunkTotal,
            totalRows: cleanEntries.length,
            updatedAt: new Date().toISOString()
          }
        }
      ]);
    }

    return { ok: true, source: 'supabase_configs', count: cleanEntries.length };
  } catch (err) {
    return {
      ok: false,
      source: 'error',
      error: err?.message || 'Failed saving student course records to Supabase.'
    };
  }
};
