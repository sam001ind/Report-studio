import { createContext, useCallback, useContext, useEffect, useMemo, useRef, useState } from 'react';
import { TOOL_CATALOG } from '../data/toolCatalog';
import { useAuth } from './AuthContext';
import { supabase } from '../supabaseClient';
import { logSecurityEvent } from '../utils/securityGuard';
import {
  PORTAL_CATEGORY_SETTING_KEY,
  createDefaultCategoryConfig,
  sanitizeCategoryConfig,
  resolveCatalogWithConfig,
  addCategoryToConfig,
  updateCategoryInConfig,
  reorderCategoryInConfig,
  removeCategoryFromConfig,
  setToolCategoryInConfig,
  bulkSetToolsCategoryInConfig,
  readLocalCategoryConfig,
  writeLocalCategoryConfig
} from '../utils/categoryConfig';

const ToolCatalogContext = createContext(null);

export const useToolCatalog = () => useContext(ToolCatalogContext);

export const ToolCatalogProvider = ({ children }) => {
  const auth = useAuth();
  const user = auth?.user || null;
  const profile = auth?.profile || null;

  const [rawConfig, setRawConfig] = useState(() => readLocalCategoryConfig(TOOL_CATALOG));
  const [cloudStatus, setCloudStatus] = useState('idle'); // 'idle' | 'syncing' | 'synced' | 'local-only'
  const [cloudNote, setCloudNote] = useState('');

  const configRef = useRef(rawConfig);
  useEffect(() => {
    configRef.current = rawConfig;
  }, [rawConfig]);

  const refreshCategoryConfig = useCallback(async () => {
    if (!user) {
      setRawConfig(readLocalCategoryConfig(TOOL_CATALOG));
      setCloudStatus('idle');
      setCloudNote('');
      return;
    }

    setCloudStatus('syncing');
    try {
      const { data, error } = await supabase
        .from('portal_settings')
        .select('setting_value, updated_at')
        .eq('setting_key', PORTAL_CATEGORY_SETTING_KEY)
        .maybeSingle();

      if (error) {
        setCloudStatus('local-only');
        setCloudNote(
          error.message?.includes('portal_settings')
            ? 'Run supabase/migrations/20261218_tool_category_config.sql in Supabase SQL Editor to sync categories across all users. Local changes still apply immediately.'
            : error.message || 'Using local category config.'
        );
        return;
      }

      if (data?.setting_value) {
        const sanitized = sanitizeCategoryConfig(
          {
            ...data.setting_value,
            updatedAt: data.setting_value.updatedAt || data.updated_at || null
          },
          TOOL_CATALOG
        );
        configRef.current = sanitized;
        setRawConfig(sanitized);
        writeLocalCategoryConfig(sanitized);
      }
      setCloudStatus('synced');
      setCloudNote('');
    } catch {
      setCloudStatus('local-only');
    }
  }, [user]);

  useEffect(() => {
    refreshCategoryConfig();
  }, [refreshCategoryConfig]);

  const persistConfigToCloud = useCallback(
    async (nextConfig, auditDetail) => {
      if (!user || !profile?.is_admin) {
        return { syncedToCloud: false, cloudWarning: '' };
      }
      setCloudStatus('syncing');
      try {
        const { error } = await supabase
          .from('portal_settings')
          .upsert(
            {
              setting_key: PORTAL_CATEGORY_SETTING_KEY,
              setting_value: nextConfig,
              updated_by: (user.email || '').toLowerCase(),
              updated_at: new Date().toISOString()
            },
            { onConflict: 'setting_key' }
          );

        if (error) {
          const msg = error.message || 'Could not sync to Supabase portal_settings.';
          setCloudStatus('local-only');
          setCloudNote(
            msg.includes('portal_settings')
              ? 'Saved in this browser. Run supabase/migrations/20261218_tool_category_config.sql in Supabase to share with all staff.'
              : msg
          );
          return { syncedToCloud: false, cloudWarning: msg };
        }

        if (auditDetail) {
          logSecurityEvent(supabase, {
            eventType: 'ADMIN_CATEGORIES_UPDATED',
            userId: user.id,
            email: user.email,
            severity: 'info',
            detail: auditDetail
          });
        }

        setCloudStatus('synced');
        setCloudNote('');
        return { syncedToCloud: true, cloudWarning: '' };
      } catch (err) {
        const msg = err?.message || 'Cloud sync unavailable.';
        setCloudStatus('local-only');
        setCloudNote(msg);
        return { syncedToCloud: false, cloudWarning: msg };
      }
    },
    [user, profile]
  );

  const applyConfigMutation = useCallback(
    async (mutateFn, buildAuditDetail) => {
      const res = mutateFn(configRef.current);
      if (!res?.ok) {
        return { ok: false, error: res?.error || 'Could not update categories.' };
      }

      const cleanNext = sanitizeCategoryConfig(res.config, TOOL_CATALOG);
      configRef.current = cleanNext;
      setRawConfig(cleanNext);
      writeLocalCategoryConfig(cleanNext);

      const detail = typeof buildAuditDetail === 'function' ? buildAuditDetail(res, cleanNext) : buildAuditDetail;
      const cloudRes = await persistConfigToCloud(cleanNext, detail);
      return {
        ...res,
        config: cleanNext,
        ...cloudRes
      };
    },
    [persistConfigToCloud]
  );

  const addCategory = useCallback(
    ({ label, accent }) =>
      applyConfigMutation(
        (cfg) => addCategoryToConfig(cfg, { label, accent }, TOOL_CATALOG),
        (res) => `Added tool category "${res.addedCategory?.label}" (${res.addedCategory?.id})`
      ),
    [applyConfigMutation]
  );

  const updateCategory = useCallback(
    (categoryId, { label, accent }) =>
      applyConfigMutation(
        (cfg) => updateCategoryInConfig(cfg, categoryId, { label, accent }, TOOL_CATALOG),
        () => `Updated tool category "${categoryId}" -> "${String(label || '').trim()}"`
      ),
    [applyConfigMutation]
  );

  const reorderCategory = useCallback(
    (categoryId, direction) =>
      applyConfigMutation(
        (cfg) => reorderCategoryInConfig(cfg, categoryId, direction, TOOL_CATALOG),
        () => `Reordered tool category "${categoryId}" (${direction})`
      ),
    [applyConfigMutation]
  );

  const removeCategory = useCallback(
    (categoryId, fallbackCategoryId) =>
      applyConfigMutation(
        (cfg) => removeCategoryFromConfig(cfg, categoryId, fallbackCategoryId, TOOL_CATALOG),
        (res) => `Removed tool category "${categoryId}" (reassigned tools to "${res.reassignedTo}")`
      ),
    [applyConfigMutation]
  );

  const assignToolCategory = useCallback(
    (toolKey, categoryId) =>
      applyConfigMutation(
        (cfg) => setToolCategoryInConfig(cfg, toolKey, categoryId, TOOL_CATALOG),
        () => `Moved tool "${toolKey}" to category "${categoryId}"`
      ),
    [applyConfigMutation]
  );

  const bulkAssignToolsCategory = useCallback(
    (toolKeys, categoryId) =>
      applyConfigMutation(
        (cfg) => bulkSetToolsCategoryInConfig(cfg, toolKeys, categoryId, TOOL_CATALOG),
        () => `Moved ${toolKeys.length} tools to category "${categoryId}"`
      ),
    [applyConfigMutation]
  );

  const resetCategoryDefaults = useCallback(
    () =>
      applyConfigMutation(
        () => ({ ok: true, config: createDefaultCategoryConfig() }),
        'Reset tool categories & assignments to default layout'
      ),
    [applyConfigMutation]
  );

  const resolved = useMemo(
    () => resolveCatalogWithConfig(TOOL_CATALOG, rawConfig),
    [rawConfig]
  );

  const value = useMemo(
    () => ({
      ...resolved,
      cloudStatus,
      cloudNote,
      refreshCategoryConfig,
      addCategory,
      updateCategory,
      reorderCategory,
      removeCategory,
      assignToolCategory,
      bulkAssignToolsCategory,
      resetCategoryDefaults
    }),
    [
      resolved,
      cloudStatus,
      cloudNote,
      refreshCategoryConfig,
      addCategory,
      updateCategory,
      reorderCategory,
      removeCategory,
      assignToolCategory,
      bulkAssignToolsCategory,
      resetCategoryDefaults
    ]
  );

  return (
    <ToolCatalogContext.Provider value={value}>
      {children}
    </ToolCatalogContext.Provider>
  );
};
