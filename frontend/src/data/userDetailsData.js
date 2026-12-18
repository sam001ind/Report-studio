// Kannur University Faculty & User Details Directory
// Privacy-hardened: personal contact records are NOT bundled in public static assets.
// They are loaded on demand after authentication from Supabase (RLS-protected)
// and cached strictly with per-session AES-256-GCM encryption.

import {
  getEncryptedStorageItem,
  setEncryptedStorageItem,
  isSessionVaultUnlocked
} from '../utils/securityCrypto.js';

export const USER_DETAILS_STORAGE_KEY = 'kannur_user_details_directory';
export const USER_DETAILS_CONFIG_NAME = 'kannur_user_details_directory';

export const USER_DETAILS_HEADERS = [
  'College Code',
  'College Name',
  'College District',
  'Name',
  'Mobile',
  'Email',
  'Faculty Index'
];

// Kept empty intentionally so no PII (names, mobile numbers, emails) ships inside the client JS bundle.
export const DEFAULT_USER_DETAILS = [];

export const normalizeUserDetailRecord = (u = {}) => {
  if (Array.isArray(u)) {
    return {
      collegeCode: String(u[0] ?? '').trim(),
      collegeName: String(u[1] ?? '').trim(),
      collegeDistrict: String(u[2] ?? '').trim(),
      name: String(u[3] ?? '').trim(),
      mobile: String(u[4] ?? '').trim(),
      email: String(u[5] ?? '').trim(),
      facultyIndex: String(u[6] ?? '').trim()
    };
  }
  return {
    collegeCode: String(u.collegeCode ?? u.college_code ?? '').trim(),
    collegeName: String(u.collegeName ?? u.college_name ?? '').trim(),
    collegeDistrict: String(u.collegeDistrict ?? u.college_district ?? '').trim(),
    name: String(u.name ?? '').trim(),
    mobile: String(u.mobile ?? '').trim(),
    email: String(u.email ?? '').trim(),
    facultyIndex: String(u.facultyIndex ?? u.faculty_index ?? '').trim()
  };
};

export const toCompactUserTuple = (u = {}) => [
  u.collegeCode || '',
  u.collegeName || '',
  u.collegeDistrict || '',
  u.name || '',
  u.mobile || '',
  u.email || '',
  u.facultyIndex || ''
];

const normField = (v) => String(v ?? '').replace(/\s+/g, ' ').trim().toLowerCase();

const userScore = (u) =>
  (u.facultyIndex ? 4 : 0) +
  (u.email ? 2 : 0) +
  (u.mobile ? 2 : 0) +
  (u.collegeCode ? 1 : 0) +
  (u.collegeName ? 1 : 0);

/**
 * Checks if candidate User Detail duplicates an existing record (ignoring ignoreIdx during edits).
 */
export const findDuplicateUserDetail = (candidate = {}, list = [], ignoreIdx = -1) => {
  const c = normalizeUserDetailRecord(candidate);
  const cFi = normField(c.facultyIndex);
  const cName = normField(c.name);
  const cEmail = normField(c.email);
  const cCode = normField(c.collegeCode);
  const cMob = normField(c.mobile);

  for (let i = 0; i < list.length; i++) {
    if (i === ignoreIdx) continue;
    const e = normalizeUserDetailRecord(list[i]);
    const eFi = normField(e.facultyIndex);
    const eName = normField(e.name);
    const eEmail = normField(e.email);
    const eCode = normField(e.collegeCode);
    const eMob = normField(e.mobile);

    if (cFi && eFi && cFi === eFi && cName === eName) {
      return { record: e, index: i, reason: `Faculty Index "${c.facultyIndex}" (${c.name || e.name})` };
    }
    if (cEmail && eEmail && cEmail === eEmail && cName === eName && cCode === eCode) {
      return { record: e, index: i, reason: `Email "${c.email}" with College "${c.collegeCode || '-'}"` };
    }
    if (
      cMob && eMob && cMob === eMob &&
      cName && eName && cName === eName &&
      cCode === eCode &&
      cFi === eFi
    ) {
      return { record: e, index: i, reason: `Mobile "${c.mobile}" (${c.name})` };
    }
  }
  return null;
};

/**
 * Deduplicates User Details arrays cleanly, preferring richer records (with Faculty Index populated).
 */
export const dedupeUserDetails = (records = []) => {
  const unique = [];
  const exactMap = new Map();
  const fiNameMap = new Map();
  const emailNameCodeMap = new Map();
  let removedCount = 0;

  const replaceIfRicher = (idx, nextRec) => {
    if (idx === undefined || idx < 0 || idx >= unique.length) return;
    if (userScore(nextRec) > userScore(unique[idx])) {
      unique[idx] = nextRec;
    }
  };

  for (const raw of records || []) {
    const rec = normalizeUserDetailRecord(raw);
    const fi = normField(rec.facultyIndex);
    const name = normField(rec.name);
    const email = normField(rec.email);
    const code = normField(rec.collegeCode);

    const exactKey = `${email}|${fi}|${name}|${code}`;
    if (exactMap.has(exactKey)) {
      removedCount++;
      replaceIfRicher(exactMap.get(exactKey), rec);
      continue;
    }

    if (fi) {
      const fiKey = `${fi}|${name}`;
      if (fiNameMap.has(fiKey)) {
        removedCount++;
        replaceIfRicher(fiNameMap.get(fiKey), rec);
        continue;
      }
    }

    if (email && name) {
      const encKey = `${email}|${name}|${code}`;
      if (emailNameCodeMap.has(encKey)) {
        const existingIdx = emailNameCodeMap.get(encKey);
        const existingFi = normField(unique[existingIdx]?.facultyIndex);
        if (!fi || !existingFi || fi === existingFi) {
          removedCount++;
          replaceIfRicher(existingIdx, rec);
          if (fi && !existingFi) {
            fiNameMap.set(`${fi}|${name}`, existingIdx);
          }
          continue;
        }
      }
    }

    const newIdx = unique.length;
    unique.push(rec);
    exactMap.set(exactKey, newIdx);
    if (fi) fiNameMap.set(`${fi}|${name}`, newIdx);
    if (email && name) emailNameCodeMap.set(`${email}|${name}|${code}`, newIdx);
  }

  return { records: unique, removedCount };
};

/**
 * Synchronous helper never reads plaintext PII from browser storage.
 * Returns empty unless explicitly populated via authenticated async fetch/decrypt.
 */
export const loadSavedUserDetails = () => DEFAULT_USER_DETAILS;

/**
 * Decrypts cached User Details from AES-256-GCM session storage if unlocked.
 */
export const loadEncryptedUserDetails = async () => {
  if (typeof window === 'undefined' || !isSessionVaultUnlocked()) return [];
  try {
    const decrypted = await getEncryptedStorageItem(USER_DETAILS_STORAGE_KEY);
    if (!Array.isArray(decrypted) || decrypted.length === 0) return [];
    return decrypted.map(normalizeUserDetailRecord);
  } catch {
    return [];
  }
};

/**
 * Encrypts and persists User Details cleanly with AES-256-GCM (never stores plaintext in localStorage).
 */
export const saveUserDetailsToStorage = async (records = []) => {
  if (typeof window === 'undefined' || !isSessionVaultUnlocked()) return false;
  try {
    const clean = dedupeUserDetails(records).records;
    const compact = clean.map(toCompactUserTuple);
    return await setEncryptedStorageItem(USER_DETAILS_STORAGE_KEY, compact);
  } catch (err) {
    console.error('Failed encrypting user details directory for storage:', err);
    return false;
  }
};

/**
 * Fetches User Details from Supabase (authenticated RLS table `user_details`,
 * or authenticated `configs` fallback), caching strictly via AES-256-GCM.
 */
export const fetchUserDetailsFromSupabase = async (supabaseClient, userId = null) => {
  if (!supabaseClient) {
    const cached = await loadEncryptedUserDetails();
    return { records: cached, source: cached.length > 0 ? 'encrypted_cache' : 'empty' };
  }

  try {
    const { data: sessionData } = await supabaseClient.auth.getSession();
    const activeUserId = userId || sessionData?.session?.user?.id || null;
    if (!activeUserId) {
      return { records: [], source: 'unauthenticated' };
    }

    // 1. Try dedicated RLS-protected `user_details` table in 1,000-row pages
    const pageSize = 1000;
    const collected = [];
    let from = 0;
    let tableAvailable = true;

    while (true) {
      const { data, error } = await supabaseClient
        .from('user_details')
        .select('college_code, college_name, college_district, name, mobile, email, faculty_index')
        .order('id', { ascending: true })
        .range(from, from + pageSize - 1);

      if (error) {
        tableAvailable = false;
        break;
      }
      if (!Array.isArray(data) || data.length === 0) break;
      for (let i = 0; i < data.length; i++) {
        collected.push(normalizeUserDetailRecord(data[i]));
      }
      if (data.length < pageSize) break;
      from += pageSize;
    }

    if (tableAvailable && collected.length > 0) {
      const clean = dedupeUserDetails(collected).records;
      await saveUserDetailsToStorage(clean);
      return { records: clean, source: 'supabase_table' };
    }

    // 2. Fallback to authenticated `configs` record (`user_id = activeUserId`)
    const { data: cfgRow, error: cfgError } = await supabaseClient
      .from('configs')
      .select('config_data')
      .eq('name', USER_DETAILS_CONFIG_NAME)
      .eq('user_id', activeUserId)
      .order('created_at', { ascending: false })
      .limit(1)
      .maybeSingle();

    if (!cfgError && Array.isArray(cfgRow?.config_data?.records) && cfgRow.config_data.records.length > 0) {
      const normalized = cfgRow.config_data.records.map(normalizeUserDetailRecord);
      await saveUserDetailsToStorage(normalized);
      return { records: normalized, source: 'supabase_configs' };
    }
  } catch (err) {
    console.warn('Supabase User Details fetch fallback:', err);
  }

  const cached = await loadEncryptedUserDetails();
  return { records: cached, source: cached.length > 0 ? 'encrypted_cache' : 'empty' };
};

/**
 * Syncs User Details to Supabase (`user_details` table in 500-row batches,
 * or authenticated `configs` row fallback if `user_details` table is not created yet).
 */
export const syncUserDetailsToSupabase = async (supabaseClient, records = [], userId = null) => {
  if (!supabaseClient) return { ok: false, source: 'offline', error: 'Supabase client unavailable' };

  try {
    const { data: sessionData } = await supabaseClient.auth.getSession();
    const activeUserId = userId || sessionData?.session?.user?.id || null;
    if (!activeUserId) {
      return { ok: false, source: 'unauthenticated', error: 'Active login required to sync User Details' };
    }

    const cleanRecords = dedupeUserDetails(records).records;

    const { data: rpcCount, error: rpcErr } = await supabaseClient.rpc('replace_user_details', {
      p_rows: cleanRecords
    });
    if (!rpcErr) {
      return { ok: true, source: 'supabase_rpc', count: typeof rpcCount === 'number' ? rpcCount : cleanRecords.length };
    }

    // 1. Fallback to dedicated `user_details` table
    const { error: probeErr } = await supabaseClient
      .from('user_details')
      .select('id')
      .limit(1);

    if (!probeErr) {
      const { error: delErr } = await supabaseClient
        .from('user_details')
        .delete()
        .neq('id', 0);

      if (!delErr) {
        const batchSize = 500;
        for (let i = 0; i < cleanRecords.length; i += batchSize) {
          const slice = cleanRecords.slice(i, i + batchSize).map((u) => ({
            college_code: u.collegeCode || '',
            college_name: u.collegeName || '',
            college_district: u.collegeDistrict || '',
            name: u.name || '',
            mobile: u.mobile || '',
            email: u.email || '',
            faculty_index: u.facultyIndex || ''
          }));
          const { error: insErr } = await supabaseClient.from('user_details').insert(slice);
          if (insErr) throw insErr;
        }
        return { ok: true, source: 'supabase_table', count: cleanRecords.length };
      }
    }

    // 2. Fallback to authenticated `configs` table (`user_id = activeUserId`)
    const payload = {
      name: USER_DETAILS_CONFIG_NAME,
      user_id: activeUserId,
      config_data: {
        isUserDirectory: true,
        rowCount: cleanRecords.length,
        updatedAt: new Date().toISOString(),
        records: cleanRecords.map(toCompactUserTuple)
      }
    };

    const { data: existingCfg } = await supabaseClient
      .from('configs')
      .select('id')
      .eq('name', USER_DETAILS_CONFIG_NAME)
      .eq('user_id', activeUserId)
      .limit(1)
      .maybeSingle();

    if (existingCfg?.id) {
      const { error: updErr } = await supabaseClient
        .from('configs')
        .update({ config_data: payload.config_data })
        .eq('id', existingCfg.id)
        .eq('user_id', activeUserId);
      if (updErr) throw updErr;
    } else {
      const { error: insErr } = await supabaseClient
        .from('configs')
        .insert([payload]);
      if (insErr) throw insErr;
    }

    return { ok: true, source: 'supabase_configs', count: cleanRecords.length };
  } catch (err) {
    return { ok: false, source: 'error', error: err?.message || 'Supabase sync failed' };
  }
};

/**
 * Scans a worksheet AoA for User Details columns and extracts clean 7-field records.
 */
export const parseUserDetailsFromAoA = (aoa = []) => {
  if (!Array.isArray(aoa) || aoa.length < 2) return [];
  const norm = (v) => String(v || '').toLowerCase().replace(/[^a-z0-9]/g, '');

  for (let rIdx = 0; rIdx < Math.min(10, aoa.length); rIdx++) {
    const row = aoa[rIdx];
    if (!Array.isArray(row)) continue;

    let colCode = -1, colCollege = -1, colDistrict = -1, colName = -1, colMobile = -1, colEmail = -1, colFacultyIdx = -1;
    row.forEach((cell, idx) => {
      const token = norm(cell);
      if (!token) return;
      if (colCode === -1 && (token === 'collegecode' || token === 'colcode')) colCode = idx;
      if (colCollege === -1 && (token === 'collegename' || token === 'college')) colCollege = idx;
      if (colDistrict === -1 && (token === 'collegedistrict' || token === 'district')) colDistrict = idx;
      if (colName === -1 && (token === 'name' || token === 'facultyname' || token === 'username')) colName = idx;
      if (colMobile === -1 && (token === 'mobile' || token === 'mobileno' || token === 'phone' || token === 'phonenumber')) colMobile = idx;
      if (colEmail === -1 && (token === 'email' || token === 'emailid' || token === 'mail')) colEmail = idx;
      if (colFacultyIdx === -1 && (token === 'facultyindex' || token === 'facultyid' || token === 'indexno')) colFacultyIdx = idx;
    });

    // Require Name + (Mobile or Faculty Index or College District) so we do not misclassify College Email Directory sheets
    if (colName !== -1 && (colMobile !== -1 || colFacultyIdx !== -1 || colDistrict !== -1)) {
      const extracted = [];
      for (let r = rIdx + 1; r < aoa.length; r++) {
        const d = aoa[r];
        if (!Array.isArray(d)) continue;
        const collegeCode = String(colCode !== -1 ? d[colCode] ?? '' : '').trim();
        const collegeName = String(colCollege !== -1 ? d[colCollege] ?? '' : '').trim();
        const collegeDistrict = String(colDistrict !== -1 ? d[colDistrict] ?? '' : '').trim();
        const name = String(d[colName] ?? '').trim();
        const mobile = String(colMobile !== -1 ? d[colMobile] ?? '' : '').trim();
        const email = String(colEmail !== -1 ? d[colEmail] ?? '' : '').trim();
        const facultyIndex = String(colFacultyIdx !== -1 ? d[colFacultyIdx] ?? '' : '').trim();

        if (!name && !mobile && !email && !collegeName && !collegeCode) continue;
        extracted.push({ collegeCode, collegeName, collegeDistrict, name, mobile, email, facultyIndex });
      }
      return extracted;
    }
  }
  return [];
};
