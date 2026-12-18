// College Email Directory & Exam Date Utilities
// Privacy-hardened: institutional email addresses are NOT bundled in public JS assets.
// They are loaded on demand after authentication from Supabase and cached strictly with AES-256-GCM.

import {
  getEncryptedStorageItem,
  setEncryptedStorageItem,
  isSessionVaultUnlocked
} from './securityCrypto.js';

export const COLLEGE_EMAILS_STORAGE_KEY = 'kannur_college_email_directory';
export const COLLEGE_EMAIL_MAP_STORAGE_KEY = 'reportstudio_college_email_directory';
export const COLLEGE_EMAILS_CONFIG_NAME = 'kannur_college_email_directory';

// Kept empty intentionally so no institutional emails ship inside the public JS bundle.
export const DEFAULT_COLLEGE_EMAILS = [];

export const normalizeCollegeEmailRecord = (item = {}) => ({
  code: String(item.code ?? '').trim().toUpperCase(),
  name: String(item.name ?? '').trim(),
  email: String(item.email ?? '').trim().toLowerCase()
});

export const findDuplicateCollegeEmail = (candidate = {}, list = [], ignoreIdx = -1) => {
  const c = normalizeCollegeEmailRecord(candidate);
  const cName = c.name.replace(/\s+/g, ' ').trim().toLowerCase();
  for (let i = 0; i < (list || []).length; i++) {
    if (i === ignoreIdx) continue;
    const e = normalizeCollegeEmailRecord(list[i]);
    if (c.code && e.code && c.code === e.code) {
      return { record: e, index: i, reason: `College Code "${c.code}"` };
    }
    const eName = e.name.replace(/\s+/g, ' ').trim().toLowerCase();
    if (cName && eName && cName === eName) {
      return { record: e, index: i, reason: `College Name "${c.name}"` };
    }
  }
  return null;
};

export const dedupeCollegeEmails = (records = []) => {
  const unique = [];
  const seenCodes = new Set();
  const seenNames = new Set();
  let removedCount = 0;

  for (const raw of records || []) {
    const clean = normalizeCollegeEmailRecord(raw);
    if (!clean.email) continue;
    const nameKey = clean.name.replace(/\s+/g, ' ').trim().toLowerCase();
    if ((clean.code && seenCodes.has(clean.code)) || (nameKey && seenNames.has(nameKey))) {
      removedCount++;
      continue;
    }
    if (clean.code) seenCodes.add(clean.code);
    if (nameKey) seenNames.add(nameKey);
    unique.push(clean);
  }
  return { records: unique, removedCount };
};

export const collegeEmailsToLookupMap = (list = []) => {
  const mapObj = {};
  (list || []).forEach((item) => {
    const clean = normalizeCollegeEmailRecord(item);
    if (!clean.email) return;
    if (clean.code) {
      mapObj[clean.code.toLowerCase()] = { code: clean.code, name: clean.name, email: clean.email };
    }
    if (clean.name) {
      mapObj[clean.name.toLowerCase()] = { code: clean.code, name: clean.name, email: clean.email };
    }
  });
  return mapObj;
};

export const loadEncryptedCollegeEmails = async () => {
  if (typeof window === 'undefined' || !isSessionVaultUnlocked()) return [];
  try {
    const decrypted = await getEncryptedStorageItem(COLLEGE_EMAILS_STORAGE_KEY);
    if (Array.isArray(decrypted) && decrypted.length > 0) {
      return decrypted.map(normalizeCollegeEmailRecord);
    }
    const legacyMap = await getEncryptedStorageItem(COLLEGE_EMAIL_MAP_STORAGE_KEY);
    if (legacyMap && typeof legacyMap === 'object' && !Array.isArray(legacyMap)) {
      const unique = new Map();
      Object.values(legacyMap).forEach((entry) => {
        if (entry && entry.email) {
          const norm = normalizeCollegeEmailRecord(entry);
          unique.set(`${norm.code}_${norm.email}`, norm);
        }
      });
      return Array.from(unique.values());
    }
  } catch {
    return [];
  }
  return [];
};

export const saveCollegeEmailsToStorage = async (records = []) => {
  if (typeof window === 'undefined' || !isSessionVaultUnlocked()) return false;
  try {
    const normalized = dedupeCollegeEmails(records).records;
    await setEncryptedStorageItem(COLLEGE_EMAILS_STORAGE_KEY, normalized);
    await setEncryptedStorageItem(COLLEGE_EMAIL_MAP_STORAGE_KEY, collegeEmailsToLookupMap(normalized));
    return true;
  } catch (err) {
    console.error('Failed encrypting college email directory for storage:', err);
    return false;
  }
};

export const fetchCollegeEmailsFromSupabase = async (supabaseClient, userId = null) => {
  if (!supabaseClient) {
    const cached = await loadEncryptedCollegeEmails();
    return { records: cached, source: cached.length > 0 ? 'encrypted_cache' : 'empty' };
  }

  try {
    const { data: sessionData } = await supabaseClient.auth.getSession();
    const activeUserId = userId || sessionData?.session?.user?.id || null;
    if (!activeUserId) {
      return { records: [], source: 'unauthenticated' };
    }

    const { data: rows, error } = await supabaseClient
      .from('master_college_emails')
      .select('code, name, email')
      .order('code', { ascending: true });

    if (!error && Array.isArray(rows) && rows.length > 0) {
      const normalized = rows.map(normalizeCollegeEmailRecord);
      await saveCollegeEmailsToStorage(normalized);
      return { records: normalized, source: 'supabase_table' };
    }

    const { data: cfgRow, error: cfgErr } = await supabaseClient
      .from('configs')
      .select('config_data')
      .eq('name', COLLEGE_EMAILS_CONFIG_NAME)
      .eq('user_id', activeUserId)
      .order('created_at', { ascending: false })
      .limit(1)
      .maybeSingle();

    if (!cfgErr && Array.isArray(cfgRow?.config_data?.records) && cfgRow.config_data.records.length > 0) {
      const normalized = cfgRow.config_data.records.map(normalizeCollegeEmailRecord);
      await saveCollegeEmailsToStorage(normalized);
      return { records: normalized, source: 'supabase_configs' };
    }
  } catch (err) {
    console.warn('Supabase College Emails fetch fallback:', err);
  }

  const cached = await loadEncryptedCollegeEmails();
  return { records: cached, source: cached.length > 0 ? 'encrypted_cache' : 'empty' };
};

export const syncCollegeEmailsToSupabase = async (supabaseClient, records = [], userId = null) => {
  if (!supabaseClient) return { ok: false, source: 'offline', error: 'Supabase client unavailable' };

  try {
    const { data: sessionData } = await supabaseClient.auth.getSession();
    const activeUserId = userId || sessionData?.session?.user?.id || null;
    if (!activeUserId) {
      return { ok: false, source: 'unauthenticated', error: 'Active login required to sync College Emails' };
    }

    const normalized = dedupeCollegeEmails(records).records;

    const { data: rpcCount, error: rpcErr } = await supabaseClient.rpc('replace_master_college_emails', {
      p_rows: normalized
    });
    if (!rpcErr) {
      return { ok: true, source: 'supabase_rpc', count: typeof rpcCount === 'number' ? rpcCount : normalized.length };
    }

    const { error: probeErr } = await supabaseClient.from('master_college_emails').select('id').limit(1);
    if (!probeErr) {
      const { error: delErr } = await supabaseClient.from('master_college_emails').delete().neq('id', 0);
      if (!delErr) {
        if (normalized.length > 0) {
          const { error: insErr } = await supabaseClient.from('master_college_emails').insert(normalized);
          if (insErr) throw insErr;
        }
        return { ok: true, source: 'supabase_table', count: normalized.length };
      }
    }

    const payload = {
      name: COLLEGE_EMAILS_CONFIG_NAME,
      user_id: activeUserId,
      config_data: {
        isCollegeEmails: true,
        rowCount: normalized.length,
        updatedAt: new Date().toISOString(),
        records: normalized
      }
    };

    const { data: existingCfg } = await supabaseClient
      .from('configs')
      .select('id')
      .eq('name', COLLEGE_EMAILS_CONFIG_NAME)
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
      const { error: insErr } = await supabaseClient.from('configs').insert([payload]);
      if (insErr) throw insErr;
    }

    return { ok: true, source: 'supabase_configs', count: normalized.length };
  } catch (err) {
    return { ok: false, source: 'error', error: err?.message || 'Supabase sync failed' };
  }
};

// Strict DD/MM/YYYY date normalizer
export const formatExamDate = (raw) => {
  if (raw === null || raw === undefined || raw === '') return '';
  const s = String(raw).trim();
  if (!s) return '';

  // Excel serial number (e.g. 45600)
  if (/^\d{5}$/.test(s)) {
    const serial = parseInt(s, 10);
    if (serial > 30000 && serial < 60000) {
      const utcDays = serial - 25569;
      const d = new Date(utcDays * 86400 * 1000);
      d.setHours(12, 0, 0, 0);
      const dd = String(d.getDate()).padStart(2, '0');
      const mm = String(d.getMonth() + 1).padStart(2, '0');
      const yyyy = d.getFullYear();
      return `${dd}/${mm}/${yyyy}`;
    }
  }

  // Already DD/MM/YYYY
  const ddmmyyyy = s.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{4})$/);
  if (ddmmyyyy) {
    const [, d, m, y] = ddmmyyyy;
    return `${d.padStart(2, '0')}/${m.padStart(2, '0')}/${y}`;
  }

  // YYYY-MM-DD
  const yyyymmdd = s.match(/^(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})/);
  if (yyyymmdd) {
    const [, y, m, d] = yyyymmdd;
    return `${d.padStart(2, '0')}/${m.padStart(2, '0')}/${y}`;
  }

  const dt = new Date(s);
  if (!isNaN(dt.getTime())) {
    const dd = String(dt.getDate()).padStart(2, '0');
    const mm = String(dt.getMonth() + 1).padStart(2, '0');
    const yyyy = dt.getFullYear();
    return `${dd}/${mm}/${yyyy}`;
  }

  return s;
};

export const normalizeKey = (key) => String(key || '').toLowerCase().replace(/[^a-z0-9]/g, '');
