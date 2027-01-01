/**
 * Report Template Studio — Supabase Cloud Template Persistence Service
 *
 * Uses guaranteed columns on public.templates (id, user_id, name, layout_data, created_at)
 * so it works immediately with existing databases while storing category, description,
 * and updatedAt cleanly inside layout_data JSONB. Mirrors saves into encrypted local cache.
 */
import { supabase } from '../supabaseClient.js';
import { getEncryptedStorageItem, setEncryptedStorageItem } from './securityCrypto.js';

export const TEMPLATE_CATEGORIES = [
  'General',
  'Analytics',
  'Statutory / Enrolment',
  'Examination',
  'Finance',
  'Administrative',
  'HR / Operations',
  'Academic'
];

/**
 * Downscales large uploaded logos so Supabase template payloads stay fast and compact
 * while remaining crisp in both PDF and Excel exports.
 */
export const optimizeLogoDataUrl = (dataUrl, maxDim = 480) =>
  new Promise((resolve) => {
    if (!dataUrl || typeof dataUrl !== 'string') return resolve(dataUrl || '');
    if (typeof document === 'undefined' || typeof Image === 'undefined') {
      return resolve(dataUrl);
    }

    const img = new Image();
    img.onload = () => {
      try {
        const w = img.naturalWidth || img.width;
        const h = img.naturalHeight || img.height;
        if (!w || !h || (w <= maxDim && h <= maxDim && dataUrl.length < 180000)) {
          return resolve(dataUrl);
        }
        const scale = Math.min(1, maxDim / Math.max(w, h));
        const tw = Math.max(1, Math.round(w * scale));
        const th = Math.max(1, Math.round(h * scale));
        const canvas = document.createElement('canvas');
        canvas.width = tw;
        canvas.height = th;
        const ctx = canvas.getContext('2d');
        ctx.drawImage(img, 0, 0, tw, th);
        let out = canvas.toDataURL('image/png');
        if (out.length > 320000) {
          out = canvas.toDataURL('image/jpeg', 0.88);
        }
        resolve(out);
      } catch {
        resolve(dataUrl);
      }
    };
    img.onerror = () => resolve(dataUrl);
    img.src = dataUrl;
  });

const getSignedInUser = async () => {
  try {
    const { data, error } = await supabase.auth.getUser();
    if (error || !data?.user?.id) return null;
    return data.user;
  } catch {
    return null;
  }
};

const normalizeRecord = (row, storage) => {
  const ld = row?.layout_data || {};
  return {
    id: row.id,
    name: row.name || ld.name || 'Untitled Template',
    description: ld.description || '',
    category: ld.category || 'General',
    layout_data: ld,
    created_at: row.created_at || ld.createdAt || null,
    updated_at: ld.updatedAt || row.updated_at || row.created_at || null,
    storage
  };
};

const readLocalCache = async () => {
  try {
    const raw = await getEncryptedStorageItem('saved_templates');
    return Array.isArray(raw) ? raw : [];
  } catch {
    return [];
  }
};

const writeLocalCache = async (items) => {
  try {
    await setEncryptedStorageItem('saved_templates', items);
  } catch {
    // Non-fatal in restricted storage modes
  }
};

/**
 * Lists all saved templates from Supabase (when signed in) merged with local encrypted cache.
 */
export const listSavedStudioTemplates = async () => {
  const user = await getSignedInUser();
  let cloudRows = [];
  let cloudError = '';
  let cloudConnected = Boolean(user);

  if (user) {
    try {
      const { data, error } = await supabase
        .from('templates')
        .select('id, name, layout_data, created_at, user_id')
        .eq('user_id', user.id)
        .order('created_at', { ascending: false });
      if (error) {
        cloudError = error.message || 'Could not load templates from Supabase.';
        cloudConnected = false;
      } else if (Array.isArray(data)) {
        cloudRows = data.map((r) => normalizeRecord(r, 'cloud'));
      }
    } catch (err) {
      cloudError = err.message || 'Network error while reaching Supabase.';
      cloudConnected = false;
    }
  }

  const localRaw = await readLocalCache();
  const localRows = localRaw.map((r) => normalizeRecord(r, 'local'));

  const merged = [...cloudRows];
  localRows.forEach((loc) => {
    const match = merged.some(
      (c) => String(c.id) === String(loc.id) || c.name.trim().toLowerCase() === loc.name.trim().toLowerCase()
    );
    if (!match) merged.push(loc);
  });

  merged.sort((a, b) => new Date(b.updated_at || b.created_at || 0) - new Date(a.updated_at || a.created_at || 0));

  return {
    templates: merged,
    cloudConnected,
    cloudError,
    userEmail: user?.email || ''
  };
};

/**
 * Saves or updates a template in Supabase public.templates (and updates encrypted local cache).
 * Explicitly surfaces any cloud error instead of silently swallowing it.
 */
export const saveStudioTemplateToCloud = async ({
  name,
  description = '',
  category = 'General',
  config,
  existingId = null,
  overwriteByName = true
}) => {
  const cleanName = String(name || '').trim();
  if (!cleanName) {
    return { ok: false, savedToCloud: false, cloudError: 'Template name is required.' };
  }

  const nowIso = new Date().toISOString();
  // Guard Supabase payload size: strip large un-embedded lookup datasets > 500 rows
  const safeConfig = config && config.lookupJoin
    ? {
        ...config,
        lookupJoin: {
          ...config.lookupJoin,
          inlineRows: (config.lookupJoin.saveInlineInTemplate && Array.isArray(config.lookupJoin.inlineRows) && config.lookupJoin.inlineRows.length <= 500)
            ? config.lookupJoin.inlineRows
            : []
        }
      }
    : config;

  const layoutData = {
    schema: 'opsgrid-report-template-v2',
    name: cleanName,
    description: String(description || '').trim(),
    category: category || 'General',
    archetype: 'CUSTOM_TABULAR',
    config: safeConfig,
    updatedAt: nowIso,
    createdAt: nowIso
  };

  const user = await getSignedInUser();
  let savedToCloud = false;
  let cloudError = '';
  let action = 'created';
  let finalRecord = {
    id: existingId || `tpl_${Date.now()}`,
    name: cleanName,
    description: layoutData.description,
    category: layoutData.category,
    layout_data: layoutData,
    created_at: nowIso,
    updated_at: nowIso,
    storage: 'local'
  };

  if (user) {
    try {
      let targetId = existingId && !String(existingId).startsWith('tpl_') ? existingId : null;

      if (!targetId && overwriteByName) {
        const { data: existingList, error: findErr } = await supabase
          .from('templates')
          .select('id, name, layout_data')
          .eq('user_id', user.id);
        if (!findErr && Array.isArray(existingList)) {
          const hit = existingList.find(
            (r) => String(r.name || '').trim().toLowerCase() === cleanName.toLowerCase()
          );
          if (hit) {
            targetId = hit.id;
            if (hit.layout_data?.createdAt) {
              layoutData.createdAt = hit.layout_data.createdAt;
            }
          }
        }
      }

      if (targetId) {
        const { data, error } = await supabase
          .from('templates')
          .update({ name: cleanName, layout_data: layoutData })
          .eq('id', targetId)
          .eq('user_id', user.id)
          .select('id, name, layout_data, created_at, user_id')
          .single();

        if (error) {
          cloudError = error.message || 'Failed to update template in Supabase.';
        } else if (data) {
          savedToCloud = true;
          action = 'updated';
          finalRecord = normalizeRecord(data, 'cloud');
        }
      } else {
        const { data, error } = await supabase
          .from('templates')
          .insert([{ name: cleanName, layout_data: layoutData, user_id: user.id }])
          .select('id, name, layout_data, created_at, user_id')
          .single();

        if (error) {
          cloudError = error.message || 'Failed to save template in Supabase.';
        } else if (data) {
          savedToCloud = true;
          action = 'created';
          finalRecord = normalizeRecord(data, 'cloud');
        }
      }
    } catch (err) {
      cloudError = err.message || 'Network error while saving to Supabase.';
    }
  } else {
    cloudError = 'Not signed in — saved to local encrypted workspace only.';
  }

  // Always mirror to encrypted local cache
  const localRaw = await readLocalCache();
  const filtered = localRaw.filter(
    (item) =>
      String(item.id) !== String(finalRecord.id) &&
      String(item.name || '').trim().toLowerCase() !== cleanName.toLowerCase()
  );
  await writeLocalCache([finalRecord, ...filtered]);

  return {
    ok: true,
    record: finalRecord,
    savedToCloud,
    cloudError,
    action
  };
};

/**
 * Renames a saved template in Supabase (if cloud-backed) and local encrypted cache.
 */
export const renameStudioTemplateInCloud = async (id, newName, existingLayoutData = {}) => {
  const cleanName = String(newName || '').trim();
  if (!cleanName) return { ok: false, cloudError: 'Name cannot be empty.' };

  const nowIso = new Date().toISOString();
  const updatedLayout = { ...existingLayoutData, name: cleanName, updatedAt: nowIso };
  let savedToCloud = false;
  let cloudError = '';

  const user = await getSignedInUser();
  if (user && id && !String(id).startsWith('tpl_')) {
    try {
      const { error } = await supabase
        .from('templates')
        .update({ name: cleanName, layout_data: updatedLayout })
        .eq('id', id)
        .eq('user_id', user.id);
      if (error) cloudError = error.message;
      else savedToCloud = true;
    } catch (err) {
      cloudError = err.message;
    }
  }

  const localRaw = await readLocalCache();
  const nextLocal = localRaw.map((item) =>
    String(item.id) === String(id)
      ? { ...item, name: cleanName, layout_data: updatedLayout, updated_at: nowIso }
      : item
  );
  await writeLocalCache(nextLocal);

  return { ok: true, savedToCloud, cloudError };
};

/**
 * Deletes a template from Supabase (when signed in) and encrypted local cache.
 */
export const deleteStudioTemplateFromCloud = async (id, name = '') => {
  let deletedFromCloud = false;
  let cloudError = '';
  const user = await getSignedInUser();

  if (user && id && !String(id).startsWith('tpl_')) {
    try {
      const { error } = await supabase
        .from('templates')
        .delete()
        .eq('id', id)
        .eq('user_id', user.id);
      if (error) cloudError = error.message;
      else deletedFromCloud = true;
    } catch (err) {
      cloudError = err.message;
    }
  }

  const localRaw = await readLocalCache();
  const nextLocal = localRaw.filter(
    (item) =>
      String(item.id) !== String(id) &&
      (!name || String(item.name || '').trim().toLowerCase() !== String(name).trim().toLowerCase())
  );
  await writeLocalCache(nextLocal);

  return { ok: true, deletedFromCloud, cloudError };
};
