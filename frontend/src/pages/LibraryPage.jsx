import { useEffect, useState, useCallback, useRef, useMemo } from 'react';
import {
  Sparkles,
  Plus,
  Trash2,
  FolderOpen,
  Download,
  Upload,
  Copy,
  FileSpreadsheet,
  ArrowRight,
  Layers,
  LayoutTemplate,
  SlidersHorizontal,
  Cloud,
  HardDrive,
  Search,
  Pencil,
  Check,
  X,
  RefreshCw
} from 'lucide-react';
import { supabase } from '../supabaseClient';
import { getEncryptedStorageItem, setEncryptedStorageItem } from '../utils/securityCrypto';
import { confirmDialog, toast } from '../components/ui/feedback';
import {
  STUDIO_BLUEPRINTS,
  REPORT_THEME_PRESETS,
  migrateLegacyTemplate
} from '../utils/reportStudioEngine';
import {
  TEMPLATE_CATEGORIES,
  listSavedStudioTemplates,
  saveStudioTemplateToCloud,
  renameStudioTemplateInCloud,
  deleteStudioTemplateFromCloud
} from '../utils/reportStudioSupabase';
import { safeFileName } from '../utils/pdf/reportPdf';

const LibraryPage = ({ onLoadTemplate, onMigratePipeline }) => {
  const [templates, setTemplates] = useState([]);
  const [legacyConfigs, setLegacyConfigs] = useState([]);
  const [cloudConnected, setCloudConnected] = useState(false);
  const [cloudError, setCloudError] = useState('');
  const [userEmail, setUserEmail] = useState('');
  const [loading, setLoading] = useState(true);
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedCategory, setSelectedCategory] = useState('All');
  const [renamingId, setRenamingId] = useState(null);
  const [renameValue, setRenameValue] = useState('');
  const importInputRef = useRef(null);

  const fetchLibrary = useCallback(async () => {
    setLoading(true);
    const tplRes = await listSavedStudioTemplates();
    setTemplates(tplRes.templates);
    setCloudConnected(tplRes.cloudConnected);
    setCloudError(tplRes.cloudError);
    setUserEmail(tplRes.userEmail);

    // Also inspect legacy saved pipelines (only shown if any exist)
    let authUserId = null;
    try {
      const { data: authData } = await supabase.auth.getUser();
      if (authData?.user?.id) authUserId = authData.user.id;
    } catch {
      // ignore
    }

    let cloudConfigs = [];
    if (authUserId) {
      const { data: configsData } = await supabase
        .from('configs')
        .select('id, name, created_at, config_data')
        .not('config_data->>isDataset', 'eq', 'true')
        .eq('user_id', authUserId);
      if (configsData) cloudConfigs = configsData;
    }

    let localConfigs = [];
    try {
      const decConfigs = await getEncryptedStorageItem('saved_configs');
      if (Array.isArray(decConfigs)) localConfigs = decConfigs;
    } catch {
      // ignore
    }

    const combinedConfigs = [...cloudConfigs];
    localConfigs.forEach((lc) => {
      if (!combinedConfigs.some((c) => c.name === lc.name || c.id === lc.id)) {
        combinedConfigs.push(lc);
      }
    });
    setLegacyConfigs(combinedConfigs);
    setLoading(false);
  }, []);

  useEffect(() => {
    fetchLibrary();
  }, [fetchLibrary]);

  const filteredTemplates = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return templates.filter((t) => {
      if (selectedCategory !== 'All' && (t.category || 'General') !== selectedCategory) return false;
      if (!q) return true;
      return (
        String(t.name || '').toLowerCase().includes(q) ||
        String(t.description || '').toLowerCase().includes(q) ||
        String(t.category || '').toLowerCase().includes(q)
      );
    });
  }, [templates, searchQuery, selectedCategory]);

  const handleDeleteTemplate = async (tpl) => {
    const ok = await confirmDialog({
      title: `Delete "${tpl.name}"?`,
      message: tpl.storage === 'cloud'
        ? 'This permanently removes the template from your Supabase cloud library and local cache.'
        : 'This removes the template from your local encrypted cache.',
      confirmLabel: 'Delete',
      tone: 'danger'
    });
    if (!ok) return;

    const res = await deleteStudioTemplateFromCloud(tpl.id, tpl.name);
    if (res.cloudError) toast.warning(`Deleted locally; Supabase warning: ${res.cloudError}`);
    else toast.success(`Deleted "${tpl.name}".`);
    fetchLibrary();
  };

  const handleDeleteLegacyConfig = async (cfg) => {
    const ok = await confirmDialog({
      title: `Delete "${cfg.name}"?`,
      message: 'This removes the legacy pipeline configuration.',
      confirmLabel: 'Delete',
      tone: 'danger'
    });
    if (!ok) return;
    try { await supabase.from('configs').delete().eq('id', cfg.id); } catch { /* ignore */ }
    try {
      const dec = await getEncryptedStorageItem('saved_configs');
      const items = Array.isArray(dec) ? dec : [];
      await setEncryptedStorageItem('saved_configs', items.filter((it) => it.id !== cfg.id));
    } catch { /* ignore */ }
    toast.success(`Deleted "${cfg.name}".`);
    fetchLibrary();
  };

  const handleDuplicateTemplate = async (tpl) => {
    const copyName = `${tpl.name} (Copy)`;
    const res = await saveStudioTemplateToCloud({
      name: copyName,
      description: tpl.description || '',
      category: tpl.category || 'General',
      config: migrateLegacyTemplate(tpl),
      overwriteByName: false
    });
    if (res.savedToCloud) toast.success(`Duplicated "${copyName}" to Supabase Cloud.`);
    else toast.info(`Duplicated "${copyName}" locally.${res.cloudError ? ` (${res.cloudError})` : ''}`);
    fetchLibrary();
  };

  const handleCommitRename = async (tpl) => {
    const next = renameValue.trim();
    if (!next || next === tpl.name) {
      setRenamingId(null);
      return;
    }
    const res = await renameStudioTemplateInCloud(tpl.id, next, tpl.layout_data);
    setRenamingId(null);
    if (res.cloudError) toast.warning(`Renamed locally; Supabase error: ${res.cloudError}`);
    else toast.success(`Renamed to "${next}".`);
    fetchLibrary();
  };

  const exportTemplateJson = (tpl) => {
    const payload = {
      schema: 'opsgrid-report-template-v2',
      name: tpl.name || 'Report_Template',
      description: tpl.description || '',
      category: tpl.category || 'General',
      config: migrateLegacyTemplate(tpl),
      exportedAt: new Date().toISOString()
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${safeFileName(tpl.name || 'Report_Template')}.template.json`;
    a.click();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    toast.success(`Exported "${tpl.name}.template.json".`);
  };

  const handleImportJson = async (e) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text());
      const config = migrateLegacyTemplate(parsed);
      const name = parsed.name || file.name.replace(/\.template\.json$/i, '').replace(/\.json$/i, '');
      const res = await saveStudioTemplateToCloud({
        name,
        description: parsed.description || 'Imported from JSON file',
        category: parsed.category || 'General',
        config,
        overwriteByName: true
      });
      toast.success(
        res.savedToCloud
          ? `Imported "${name}" to Supabase Cloud.`
          : `Imported "${name}" locally.`
      );
      fetchLibrary();
    } catch (err) {
      toast.error(`Invalid template JSON: ${err.message}`);
    }
  };

  return (
    <div style={{ padding: '24px 32px 60px', maxWidth: '1440px', margin: '0 auto', width: '100%' }}>
      {/* Header Row */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px', flexWrap: 'wrap', gap: '12px' }}>
        <div>
          <h2 style={{ margin: 0, fontSize: '21px', fontWeight: 800, display: 'flex', alignItems: 'center', gap: '9px' }}>
            <FolderOpen size={21} color="var(--accent)" /> Supabase Cloud Template Library
          </h2>
          <p style={{ margin: '4px 0 0', color: 'var(--muted)', fontSize: '13px', display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
            {cloudConnected ? (
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '2px 8px', borderRadius: '999px', background: 'rgba(16,185,129,0.14)', color: '#10b981', fontWeight: 700, fontSize: '11.5px' }}>
                <Cloud size={12} /> Synced to Supabase {userEmail ? `(${userEmail})` : ''}
              </span>
            ) : (
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', padding: '2px 8px', borderRadius: '999px', background: 'rgba(245,158,11,0.14)', color: '#f59e0b', fontWeight: 700, fontSize: '11.5px' }}>
                <HardDrive size={12} /> Local Cache Mode{cloudError ? ` — ${cloudError}` : ''}
              </span>
            )}
            <span>Save templates with logos, letterhead, narratives, and formatting for reuse anytime.</span>
          </p>
        </div>

        <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
          <button
            type="button"
            className="button secondary"
            onClick={fetchLibrary}
            title="Refresh from Supabase"
            style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', fontSize: '12.5px', padding: '8px 12px' }}
          >
            <RefreshCw size={14} /> Refresh
          </button>
          <input ref={importInputRef} type="file" accept=".json" style={{ display: 'none' }} onChange={handleImportJson} />
          <button
            type="button"
            className="button secondary"
            onClick={() => importInputRef.current?.click()}
            style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12.5px', padding: '8px 14px' }}
          >
            <Upload size={14} /> Import JSON
          </button>
          <button
            type="button"
            className="button"
            onClick={() => onLoadTemplate({ name: 'Custom Data Report', config: STUDIO_BLUEPRINTS[0].buildConfig() }, { source: 'blueprint' })}
            style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12.5px', padding: '8px 16px' }}
          >
            <Plus size={15} /> New Report Template
          </button>
        </div>
      </div>

      {/* Quick-Start Blueprints */}
      <section style={{ marginBottom: '26px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '12px' }}>
          <Sparkles size={16} color="var(--accent)" />
          <h3 style={{ margin: 0, fontSize: '13.5px', fontWeight: 800, textTransform: 'uppercase', letterSpacing: '0.03em', color: 'var(--muted)' }}>
            Quick-Start Blueprints
          </h3>
        </div>
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(260px, 1fr))', gap: '14px' }}>
          {STUDIO_BLUEPRINTS.map((bp) => (
            <div
              key={bp.id}
              className="card"
              style={{
                padding: '16px',
                display: 'flex',
                flexDirection: 'column',
                justifyContent: 'space-between',
                gap: '12px',
                borderTop: `3px solid ${bp.accent}`
              }}
            >
              <div>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '6px' }}>
                  <strong style={{ fontSize: '14px', color: 'var(--ink)' }}>{bp.name}</strong>
                  <span style={{ fontSize: '10.5px', fontWeight: 700, padding: '2px 8px', borderRadius: '999px', background: 'var(--surface-subtle)', color: 'var(--muted)', border: '1px solid var(--line)' }}>
                    {bp.category}
                  </span>
                </div>
                <p style={{ margin: 0, fontSize: '12px', color: 'var(--muted)', lineHeight: 1.45 }}>{bp.description}</p>
              </div>
              <button
                type="button"
                className="button secondary"
                onClick={() => onLoadTemplate(
                  { name: bp.name, config: bp.buildConfig(), autoAdaptToDataset: bp.autoAdaptToDataset || null },
                  { source: 'blueprint', autoAdaptToDataset: bp.autoAdaptToDataset || null }
                )}
                style={{ width: '100%', justifyContent: 'center', display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12px', padding: '7px 12px', borderColor: bp.accent, color: bp.accent }}
              >
                Use Blueprint <ArrowRight size={14} />
              </button>
            </div>
          ))}
        </div>
      </section>

      {/* Saved Cloud Templates */}
      <section className="card" style={{ padding: '22px', marginBottom: legacyConfigs.length > 0 ? '24px' : 0 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '14px', flexWrap: 'wrap', gap: '10px' }}>
          <h3 style={{ margin: 0, display: 'flex', alignItems: 'center', gap: '8px', fontSize: '15.5px', fontWeight: 800 }}>
            <LayoutTemplate size={17} color="var(--accent)" /> Saved Templates ({filteredTemplates.length})
          </h3>

          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
            <div style={{ position: 'relative', display: 'inline-flex', alignItems: 'center' }}>
              <Search size={13} style={{ position: 'absolute', left: '9px', color: 'var(--muted)' }} />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Search templates..."
                style={{ padding: '6px 10px 6px 28px', fontSize: '12px', borderRadius: '7px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)', width: '200px' }}
              />
            </div>

            <select
              value={selectedCategory}
              onChange={(e) => setSelectedCategory(e.target.value)}
              style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '7px', border: '1px solid var(--line)', background: 'var(--bg)', color: 'var(--ink)' }}
            >
              <option value="All">All Categories</option>
              {TEMPLATE_CATEGORIES.map((cat) => <option key={cat} value={cat}>{cat}</option>)}
            </select>
          </div>
        </div>

        {loading ? (
          <div style={{ textAlign: 'center', padding: '32px', color: 'var(--muted)', fontSize: '13px' }}>Loading saved templates from Supabase...</div>
        ) : filteredTemplates.length === 0 ? (
          <div style={{ padding: '28px', textAlign: 'center', background: 'var(--surface-subtle)', borderRadius: '10px', border: '1px dashed var(--line)', color: 'var(--muted)', fontSize: '13px' }}>
            {templates.length === 0
              ? 'No templates saved yet. Build your layout & logos in the Designer and click Save to store it in Supabase.'
              : 'No templates match your search or category filter.'}
          </div>
        ) : (
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(340px, 1fr))', gap: '12px' }}>
            {filteredTemplates.map((t) => {
              const cfg = migrateLegacyTemplate(t);
              const presetColor = cfg.tableTheme?.headerBg || REPORT_THEME_PRESETS[cfg.tableTheme?.preset]?.headerBg || '#0f172a';
              const accentColor = cfg.tableTheme?.accentColor || '#0284c7';
              const visibleCount = (cfg.tableColumns || []).filter((c) => c.visible !== false).length;
              const isRenaming = renamingId === t.id;

              return (
                <div
                  key={t.id || t.name}
                  style={{
                    display: 'flex',
                    flexDirection: 'column',
                    justifyContent: 'space-between',
                    gap: '12px',
                    padding: '14px 16px',
                    background: 'var(--bg)',
                    border: '1px solid var(--line)',
                    borderRadius: '10px'
                  }}
                >
                  <div>
                    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '8px', marginBottom: '6px' }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '9px', minWidth: 0, flex: 1 }}>
                        <div style={{ display: 'inline-flex', width: '24px', height: '16px', borderRadius: '4px', overflow: 'hidden', border: '1px solid var(--line)', flexShrink: 0 }}>
                          <span style={{ flex: 1, background: presetColor }} />
                          <span style={{ width: '7px', background: accentColor }} />
                        </div>
                        {isRenaming ? (
                          <div style={{ display: 'flex', alignItems: 'center', gap: '4px', flex: 1 }}>
                            <input
                              autoFocus
                              type="text"
                              value={renameValue}
                              onChange={(e) => setRenameValue(e.target.value)}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') handleCommitRename(t);
                                if (e.key === 'Escape') setRenamingId(null);
                              }}
                              style={{ flex: 1, padding: '3px 6px', fontSize: '12.5px', borderRadius: '5px', border: '1px solid var(--accent)', background: 'var(--panel)', color: 'var(--ink)' }}
                            />
                            <button type="button" onClick={() => handleCommitRename(t)} style={{ background: 'none', border: 'none', color: '#10b981', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}><Check size={14} /></button>
                            <button type="button" onClick={() => setRenamingId(null)} style={{ background: 'none', border: 'none', color: 'var(--muted)', cursor: 'pointer', padding: '2px', boxShadow: 'none' }}><X size={14} /></button>
                          </div>
                        ) : (
                          <strong style={{ fontSize: '13.5px', color: 'var(--ink)', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                            {t.name}
                          </strong>
                        )}
                      </div>

                      <span
                        style={{
                          display: 'inline-flex',
                          alignItems: 'center',
                          gap: '3px',
                          fontSize: '10px',
                          fontWeight: 700,
                          padding: '2px 7px',
                          borderRadius: '999px',
                          flexShrink: 0,
                          background: t.storage === 'cloud' ? 'rgba(16,185,129,0.14)' : 'rgba(245,158,11,0.14)',
                          color: t.storage === 'cloud' ? '#10b981' : '#f59e0b'
                        }}
                      >
                        {t.storage === 'cloud' ? <Cloud size={10} /> : <HardDrive size={10} />}
                        {t.storage === 'cloud' ? 'Supabase' : 'Local'}
                      </span>
                    </div>

                    {t.description && (
                      <p style={{ margin: '0 0 8px', fontSize: '11.5px', color: 'var(--muted)', lineHeight: 1.4 }}>
                        {t.description}
                      </p>
                    )}

                    <div style={{ display: 'flex', flexWrap: 'wrap', gap: '5px', fontSize: '10.5px', color: 'var(--muted)' }}>
                      <span style={{ padding: '2px 7px', borderRadius: '5px', background: 'var(--panel)', border: '1px solid var(--line)', fontWeight: 600 }}>
                        {t.category || 'General'}
                      </span>
                      <span style={{ padding: '2px 7px', borderRadius: '5px', background: 'var(--panel)', border: '1px solid var(--line)' }}>
                        {cfg.pageSize} · {cfg.orientation === 'landscape' ? 'Landscape' : 'Portrait'}
                      </span>
                      <span style={{ padding: '2px 7px', borderRadius: '5px', background: 'var(--panel)', border: '1px solid var(--line)' }}>
                        {visibleCount} cols
                      </span>
                      {(cfg.logo?.show || cfg.secondaryLogo?.show) && (
                        <span style={{ padding: '2px 7px', borderRadius: '5px', background: 'var(--accent-soft)', color: 'var(--accent)', fontWeight: 700 }}>
                          {cfg.logo?.show && cfg.secondaryLogo?.show ? 'Dual Logo' : 'Logo'}
                        </span>
                      )}
                      {cfg.groupBy && cfg.groupBy !== 'none' && (
                        <span style={{ padding: '2px 7px', borderRadius: '5px', background: 'var(--accent-soft)', color: 'var(--accent)', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '3px' }}>
                          <Layers size={10} /> {cfg.groupBy}
                        </span>
                      )}
                      {Array.isArray(cfg.sections) && cfg.sections.length > 0 && (
                        <span style={{ padding: '2px 7px', borderRadius: '5px', background: 'rgba(190,18,60,0.12)', color: '#be123c', fontWeight: 700 }}>
                          {cfg.sections.length}-Tab Pack
                        </span>
                      )}
                      {cfg.pivot?.enabled && cfg.pivot?.mode === 'crosstab' && (
                        <span style={{ padding: '2px 7px', borderRadius: '5px', background: 'rgba(124,58,237,0.12)', color: '#7c3aed', fontWeight: 700 }}>
                          Cross-Tab
                        </span>
                      )}
                      {cfg.lookupJoin?.enabled && (
                        <span style={{ padding: '2px 7px', borderRadius: '5px', background: 'rgba(2,132,199,0.12)', color: '#0284c7', fontWeight: 700 }}>
                          Lookup Join
                        </span>
                      )}
                      {Array.isArray(cfg.derivedFields) && cfg.derivedFields.length > 0 && (
                        <span style={{ padding: '2px 7px', borderRadius: '5px', background: 'rgba(15,118,110,0.12)', color: '#0f766e', fontWeight: 700 }}>
                          {cfg.derivedFields.length} Derived
                        </span>
                      )}
                    </div>
                  </div>

                  <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '6px', paddingTop: '8px', borderTop: '1px solid var(--line)' }}>
                    <button
                      type="button"
                      className="button"
                      onClick={() => onLoadTemplate(t, { source: 'library', storage: t.storage })}
                      style={{ padding: '5px 12px', fontSize: '12px' }}
                    >
                      Open in Designer
                    </button>
                    <div style={{ display: 'flex', gap: '4px' }}>
                      <button
                        type="button"
                        className="button secondary"
                        onClick={() => { setRenamingId(t.id); setRenameValue(t.name); }}
                        title="Rename template"
                        style={{ padding: '5px 7px' }}
                      >
                        <Pencil size={13} />
                      </button>
                      <button
                        type="button"
                        className="button secondary"
                        onClick={() => handleDuplicateTemplate(t)}
                        title="Duplicate template"
                        style={{ padding: '5px 7px' }}
                      >
                        <Copy size={13} />
                      </button>
                      <button
                        type="button"
                        className="button secondary"
                        onClick={() => exportTemplateJson(t)}
                        title="Export template JSON"
                        style={{ padding: '5px 7px' }}
                      >
                        <Download size={13} />
                      </button>
                      <button
                        type="button"
                        className="button danger"
                        onClick={() => handleDeleteTemplate(t)}
                        title="Delete template"
                        style={{ padding: '5px 7px' }}
                      >
                        <Trash2 size={13} />
                      </button>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </section>

      {/* Legacy Saved Pipelines — only displayed when any exist */}
      {legacyConfigs.length > 0 && (
        <section className="card" style={{ padding: '22px' }}>
          <h3 style={{ margin: '0 0 6px', display: 'flex', alignItems: 'center', gap: '8px', fontSize: '15px', fontWeight: 800 }}>
            <SlidersHorizontal size={16} color="var(--accent)" /> Legacy Saved Pipelines ({legacyConfigs.length})
          </h3>
          <p style={{ margin: '0 0 14px', fontSize: '12.5px', color: 'var(--muted)' }}>
            Pipelines saved from the older Report Config screen. Open any entry to automatically migrate its rules into the Designer.
          </p>
          <div style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
            {legacyConfigs.map((c) => (
              <div
                key={c.id || c.name}
                style={{
                  display: 'flex',
                  justifyContent: 'space-between',
                  alignItems: 'center',
                  gap: '12px',
                  padding: '12px 16px',
                  background: 'var(--bg)',
                  border: '1px solid var(--line)',
                  borderRadius: '8px',
                  flexWrap: 'wrap'
                }}
              >
                <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                  <FileSpreadsheet size={16} color="var(--accent)" />
                  <div>
                    <strong style={{ display: 'block', fontSize: '13.5px' }}>{c.name}</strong>
                    <span style={{ fontSize: '11.5px', color: 'var(--muted)' }}>
                      {(c.config_data?.pipeline || []).length} pipeline step(s)
                    </span>
                  </div>
                </div>
                <div style={{ display: 'flex', gap: '8px' }}>
                  <button
                    type="button"
                    className="button secondary"
                    onClick={() => onMigratePipeline(c)}
                    style={{ padding: '6px 12px', fontSize: '12px', borderColor: 'var(--accent)', color: 'var(--accent)' }}
                  >
                    Open &amp; Migrate
                  </button>
                  <button
                    type="button"
                    className="button danger"
                    onClick={() => handleDeleteLegacyConfig(c)}
                    title="Delete legacy pipeline"
                    style={{ padding: '6px 9px' }}
                  >
                    <Trash2 size={13} />
                  </button>
                </div>
              </div>
            ))}
          </div>
        </section>
      )}
    </div>
  );
};

export default LibraryPage;
