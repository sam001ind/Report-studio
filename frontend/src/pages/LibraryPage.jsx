import { useEffect, useState, useCallback, useRef } from 'react';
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
  SlidersHorizontal
} from 'lucide-react';
import { supabase } from '../supabaseClient';
import { getEncryptedStorageItem, setEncryptedStorageItem } from '../utils/securityCrypto';
import { confirmDialog, toast } from '../components/ui/feedback';
import {
  STUDIO_BLUEPRINTS,
  REPORT_THEME_PRESETS,
  migrateLegacyTemplate
} from '../utils/reportStudioEngine';
import { safeFileName } from '../utils/pdf/reportPdf';

const LibraryPage = ({ onLoadTemplate, onMigratePipeline }) => {
  const [templates, setTemplates] = useState([]);
  const [legacyConfigs, setLegacyConfigs] = useState([]);
  const [loading, setLoading] = useState(true);
  const importInputRef = useRef(null);

  const fetchLibrary = useCallback(async () => {
    setLoading(true);
    let authUserId = null;
    try {
      const { data: authData } = await supabase.auth.getUser();
      if (authData?.user?.id) authUserId = authData.user.id;
    } catch {
      // Offline or unauthenticated
    }

    let cloudConfigs = [];
    let cloudTemplates = [];
    if (authUserId) {
      const { data: configsData } = await supabase
        .from('configs')
        .select('id, name, created_at, config_data')
        .not('config_data->>isDataset', 'eq', 'true')
        .eq('user_id', authUserId);
      if (configsData) cloudConfigs = configsData;

      const { data: templatesData } = await supabase
        .from('templates')
        .select('*')
        .eq('user_id', authUserId);
      if (templatesData) cloudTemplates = templatesData;
    }

    let localConfigs = [];
    let localTemplates = [];
    try {
      const decConfigs = await getEncryptedStorageItem('saved_configs');
      const decTemplates = await getEncryptedStorageItem('saved_templates');
      if (Array.isArray(decConfigs)) localConfigs = decConfigs;
      if (Array.isArray(decTemplates)) localTemplates = decTemplates;
    } catch (e) {
      console.warn(e);
    }

    const combinedTemplates = [...cloudTemplates];
    localTemplates.forEach((lt) => {
      if (!combinedTemplates.some((t) => t.name === lt.name || t.id === lt.id)) {
        combinedTemplates.push(lt);
      }
    });

    const combinedConfigs = [...cloudConfigs];
    localConfigs.forEach((lc) => {
      if (!combinedConfigs.some((c) => c.name === lc.name || c.id === lc.id)) {
        combinedConfigs.push(lc);
      }
    });

    setTemplates(combinedTemplates);
    setLegacyConfigs(combinedConfigs);
    setLoading(false);
  }, []);

  useEffect(() => {
    fetchLibrary();
  }, [fetchLibrary]);

  const deleteItem = async (table, id, label) => {
    const ok = await confirmDialog({
      title: `Delete "${label}"?`,
      message: 'This removes the saved item from your workspace and cloud library (if signed in).',
      confirmLabel: 'Delete',
      tone: 'danger'
    });
    if (!ok) return;

    try {
      await supabase.from(table).delete().eq('id', id);
    } catch {
      // ignore cloud error
    }

    try {
      const storageKey = table === 'configs' ? 'saved_configs' : 'saved_templates';
      const dec = await getEncryptedStorageItem(storageKey);
      const items = Array.isArray(dec) ? dec : [];
      await setEncryptedStorageItem(storageKey, items.filter((it) => it.id !== id));
    } catch (e) {
      console.warn(e);
    }

    toast.success(`Deleted "${label}".`);
    fetchLibrary();
  };

  const duplicateTemplate = async (tpl) => {
    const copyName = `${tpl.name} (Copy)`;
    const layoutData = tpl.layout_data
      ? { ...tpl.layout_data, name: copyName, createdAt: new Date().toISOString() }
      : { name: copyName, config: migrateLegacyTemplate(tpl), createdAt: new Date().toISOString() };

    const newItem = {
      id: `tpl_${Date.now()}`,
      name: copyName,
      layout_data: layoutData,
      created_at: new Date().toISOString()
    };

    try {
      const existing = await getEncryptedStorageItem('saved_templates');
      const list = Array.isArray(existing) ? existing : [];
      await setEncryptedStorageItem('saved_templates', [newItem, ...list]);
      toast.success(`Duplicated as "${copyName}".`);
      fetchLibrary();
    } catch (err) {
      toast.error(`Failed to duplicate: ${err.message}`);
    }
  };

  const exportTemplateJson = (tpl) => {
    const payload = {
      schema: 'opsgrid-report-template-v2',
      name: tpl.name || 'Report_Template',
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
      const text = await file.text();
      const parsed = JSON.parse(text);
      const config = migrateLegacyTemplate(parsed);
      const name = parsed.name || file.name.replace(/\.template\.json$/i, '').replace(/\.json$/i, '');
      const newItem = {
        id: `tpl_${Date.now()}`,
        name,
        layout_data: { name, config, createdAt: new Date().toISOString() },
        created_at: new Date().toISOString()
      };
      const existing = await getEncryptedStorageItem('saved_templates');
      const list = Array.isArray(existing) ? existing : [];
      await setEncryptedStorageItem('saved_templates', [newItem, ...list.filter((t) => t.name !== name)]);
      toast.success(`Imported template "${name}".`);
      fetchLibrary();
    } catch (err) {
      toast.error(`Invalid template JSON: ${err.message}`);
    }
  };

  return (
    <div style={{ padding: '24px 32px 60px', maxWidth: '1420px', margin: '0 auto', width: '100%' }}>
      {/* Header Row */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '22px', flexWrap: 'wrap', gap: '12px' }}>
        <div>
          <h2 style={{ margin: 0, fontSize: '21px', fontWeight: 800, display: 'flex', alignItems: 'center', gap: '9px' }}>
            <FolderOpen size={21} color="var(--accent)" /> Template Library &amp; Blueprints
          </h2>
          <p style={{ margin: '4px 0 0', color: 'var(--muted)', fontSize: '13px' }}>
            Start from a ready-made blueprint, open a saved template, or import a shared <code>.template.json</code> file.
          </p>
        </div>

        <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
          <input
            ref={importInputRef}
            type="file"
            accept=".json"
            style={{ display: 'none' }}
            onChange={handleImportJson}
          />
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
      <section style={{ marginBottom: '28px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '12px' }}>
          <Sparkles size={16} color="var(--accent)" />
          <h3 style={{ margin: 0, fontSize: '14.5px', fontWeight: 800, textTransform: 'uppercase', letterSpacing: '0.03em', color: 'var(--muted)' }}>
            Quick-Start Blueprints
          </h3>
        </div>

        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(260px, 1fr))', gap: '14px' }}>
          {STUDIO_BLUEPRINTS.map((bp) => (
            <div
              key={bp.id}
              className="card"
              style={{
                padding: '18px',
                display: 'flex',
                flexDirection: 'column',
                justifyContent: 'space-between',
                gap: '14px',
                borderTop: `3px solid ${bp.accent}`
              }}
            >
              <div>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '6px' }}>
                  <strong style={{ fontSize: '14.5px', color: 'var(--ink)' }}>{bp.name}</strong>
                  <span style={{ fontSize: '10.5px', fontWeight: 700, padding: '2px 8px', borderRadius: '999px', background: 'var(--surface-subtle)', color: 'var(--muted)', border: '1px solid var(--line)' }}>
                    {bp.category}
                  </span>
                </div>
                <p style={{ margin: 0, fontSize: '12.5px', color: 'var(--muted)', lineHeight: 1.45 }}>
                  {bp.description}
                </p>
              </div>
              <button
                type="button"
                className="button secondary"
                onClick={() => onLoadTemplate({ name: bp.name, config: bp.buildConfig() }, { source: 'blueprint' })}
                style={{ width: '100%', justifyContent: 'center', display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12.5px', padding: '7px 12px', borderColor: bp.accent, color: bp.accent }}
              >
                Use Blueprint <ArrowRight size={14} />
              </button>
            </div>
          ))}
        </div>
      </section>

      {/* Saved Custom Templates */}
      <section className="card" style={{ padding: '22px', marginBottom: legacyConfigs.length > 0 ? '24px' : 0 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '14px', flexWrap: 'wrap', gap: '8px' }}>
          <h3 style={{ margin: 0, display: 'flex', alignItems: 'center', gap: '8px', fontSize: '15.5px', fontWeight: 800 }}>
            <LayoutTemplate size={17} color="var(--accent)" /> Saved Custom Templates ({templates.length})
          </h3>
          <span style={{ fontSize: '12px', color: 'var(--muted)' }}>Encrypted local workspace &amp; cloud sync</span>
        </div>

        {loading ? (
          <div style={{ textAlign: 'center', padding: '32px', color: 'var(--muted)', fontSize: '13px' }}>Loading saved templates...</div>
        ) : templates.length === 0 ? (
          <div style={{ padding: '28px', textAlign: 'center', background: 'var(--surface-subtle)', borderRadius: '10px', border: '1px dashed var(--line)', color: 'var(--muted)', fontSize: '13px' }}>
            No custom templates saved yet. Design a report in the Designer and click <strong>Save Template</strong>.
          </div>
        ) : (
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(330px, 1fr))', gap: '12px' }}>
            {templates.map((t) => {
              const cfg = migrateLegacyTemplate(t);
              const presetColor = cfg.tableTheme?.headerBg || REPORT_THEME_PRESETS[cfg.tableTheme?.preset]?.headerBg || '#0f172a';
              const accentColor = cfg.tableTheme?.accentColor || '#0284c7';
              const visibleCount = (cfg.tableColumns || []).filter((c) => c.visible !== false).length;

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
                    <div style={{ display: 'flex', alignItems: 'center', gap: '10px', marginBottom: '8px' }}>
                      <div style={{ display: 'inline-flex', width: '26px', height: '18px', borderRadius: '4px', overflow: 'hidden', border: '1px solid var(--line)', flexShrink: 0 }} title="Theme swatch">
                        <span style={{ flex: 1, background: presetColor }} />
                        <span style={{ width: '8px', background: accentColor }} />
                      </div>
                      <strong style={{ fontSize: '13.5px', color: 'var(--ink)', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                        {t.name}
                      </strong>
                    </div>

                    <div style={{ display: 'flex', flexWrap: 'wrap', gap: '6px', fontSize: '11px', color: 'var(--muted)' }}>
                      <span style={{ padding: '2px 7px', borderRadius: '5px', background: 'var(--panel)', border: '1px solid var(--line)' }}>
                        {cfg.pageSize} · {cfg.orientation === 'landscape' ? 'Landscape' : 'Portrait'}
                      </span>
                      <span style={{ padding: '2px 7px', borderRadius: '5px', background: 'var(--panel)', border: '1px solid var(--line)' }}>
                        {visibleCount} cols
                      </span>
                      {cfg.groupBy && cfg.groupBy !== 'none' && (
                        <span style={{ padding: '2px 7px', borderRadius: '5px', background: 'var(--accent-soft)', color: 'var(--accent)', fontWeight: 700, display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                          <Layers size={10} /> {cfg.groupBy}
                        </span>
                      )}
                      {cfg.pivot?.enabled && (
                        <span style={{ padding: '2px 7px', borderRadius: '5px', background: 'var(--accent-soft)', color: 'var(--accent)', fontWeight: 700 }}>
                          Pivot
                        </span>
                      )}
                    </div>
                  </div>

                  <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '6px', paddingTop: '8px', borderTop: '1px solid var(--line)' }}>
                    <button
                      type="button"
                      className="button"
                      onClick={() => onLoadTemplate(t, { source: 'library' })}
                      style={{ padding: '5px 12px', fontSize: '12px' }}
                    >
                      Open in Designer
                    </button>
                    <div style={{ display: 'flex', gap: '4px' }}>
                      <button
                        type="button"
                        className="button secondary"
                        onClick={() => duplicateTemplate(t)}
                        title="Duplicate template"
                        style={{ padding: '5px 8px' }}
                      >
                        <Copy size={13} />
                      </button>
                      <button
                        type="button"
                        className="button secondary"
                        onClick={() => exportTemplateJson(t)}
                        title="Export template JSON"
                        style={{ padding: '5px 8px' }}
                      >
                        <Download size={13} />
                      </button>
                      <button
                        type="button"
                        className="button danger"
                        onClick={() => deleteItem('templates', t.id, t.name)}
                        title="Delete template"
                        style={{ padding: '5px 8px' }}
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
            Pipelines saved from the older Report Config screen. Open any entry to automatically migrate its filters and calculated columns into the unified Designer.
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
                    onClick={() => deleteItem('configs', c.id, c.name)}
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
